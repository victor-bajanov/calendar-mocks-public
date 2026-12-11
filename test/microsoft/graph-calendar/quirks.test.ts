import { describe, expect, it } from "vitest";
import type { Fake } from "../../../src/index.ts";
import { control, createEvent, eventBody, graph, graphErrorCode, makeFake, tokenFor } from "./helpers.ts";

const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";
const ALICE = "alice@contoso.test";
const DAVE = "dave@contoso.test";
const CAROL = "carol@outlook.test";

const quirk = (name: string, params?: unknown, extra: Record<string, unknown> = {}) => ({
  quirks: [{ name, ...(params === undefined ? {} : { params }), ...extra }],
});
const setQuirks = (fake: Fake, body: unknown) => control(fake, "PUT", "/quirks", body);

/** Runs a delta round from the window to its deltaLink. */
async function deltaLink(fake: Fake, token: string): Promise<string> {
  let url: string | undefined = `/me/calendarView/delta?${WINDOW}`;
  let link: string | undefined;
  while (url) {
    const res = await graph(fake, "GET", url, { token });
    expect(res.status).toBe(200);
    url = res.body["@odata.nextLink"];
    link = res.body["@odata.deltaLink"] ?? link;
  }
  return link!;
}

const ev = (extra: Record<string, unknown> = {}) => eventBody("Planning", "2026-01-07T09:00:00", "2026-01-07T10:00:00", extra);

describe("graph-calendar quirks", () => {
  it("lists sync_token_gone, throttle, calendar_write_rejected and msa_no_teams with what they reproduce", async () => {
    const fake = await makeFake();
    const state = await control(fake, "GET", "/quirks");
    for (const name of ["sync_token_gone", "throttle", "calendar_write_rejected", "msa_no_teams"]) {
      const info = state.body.available.find((q: any) => q.name === name && q.module === "graph-calendar");
      expect(info, name).toBeDefined();
      expect(info.cites).not.toBe("");
    }
  });

  describe("sync_token_gone", () => {
    it("answers a deltaLink Graph would serve with 410 SyncStateNotFound; a new round still works", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, ALICE);
      await createEvent(fake, token, ev());
      const link = await deltaLink(fake, token);
      expect((await setQuirks(fake, quirk("sync_token_gone"))).status).toBe(200);

      const res = await graph(fake, "GET", link, { token });
      expect(res.status).toBe(410);
      expect(graphErrorCode(res)).toBe("SyncStateNotFound");
      // The initial round a client restarts with is unaffected and spends no use.
      await deltaLink(fake, token);
      expect((await control(fake, "GET", "/quirks")).body.active[0].fired).toBe(1);
    });

    it("scopes by the mailbox's owner, and stops after times", async () => {
      const fake = await makeFake();
      const a = await tokenFor(fake, ALICE);
      const d = await tokenFor(fake, DAVE);
      const la = await deltaLink(fake, a);
      const ld = await deltaLink(fake, d);
      await setQuirks(fake, quirk("sync_token_gone", undefined, { times: 1, scope: { accounts: [ALICE] } }));
      expect((await graph(fake, "GET", ld, { token: d })).status).toBe(200);
      expect((await graph(fake, "GET", la, { token: a })).status).toBe(410);
      expect((await graph(fake, "GET", la, { token: a })).status).toBe(200);
    });
  });

  describe("throttle", () => {
    it("answers 429 TooManyRequests with Retry-After instead of the handler", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, ALICE);
      await setQuirks(fake, quirk("throttle", { retry_after: 3 }));
      const res = await graph(fake, "POST", "/me/events", { token, body: ev() });
      expect(res.status).toBe(429);
      expect(res.headers.get("retry-after")).toBe("3");
      expect(graphErrorCode(res)).toBe("TooManyRequests");
      await setQuirks(fake, {});
      expect((await graph(fake, "GET", "/me/events", { token })).body.value).toEqual([]);
    });

    it("{status: 503}: ServiceNotAvailable", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, ALICE);
      await setQuirks(fake, quirk("throttle", { status: 503 }));
      const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token });
      expect(res.status).toBe(503);
      expect(res.headers.get("retry-after")).toBe("1");
      expect(graphErrorCode(res)).toBe("ServiceNotAvailable");
    });

    it("{n, every}: bursts, scoped by the token's account", async () => {
      const fake = await makeFake();
      const a = await tokenFor(fake, ALICE);
      const d = await tokenFor(fake, DAVE);
      await setQuirks(fake, quirk("throttle", { n: 2, every: 3 }, { scope: { accounts: [ALICE] } }));
      const statuses: number[] = [];
      for (let i = 0; i < 6; i++) {
        statuses.push((await graph(fake, "GET", "/me/events", { token: a })).status);
        expect((await graph(fake, "GET", "/me/events", { token: d })).status).toBe(200);
      }
      expect(statuses).toEqual([429, 429, 200, 429, 429, 200]);
    });

    it("refuses bad params", async () => {
      const fake = await makeFake();
      // Graph throttles with 429 or 503 only, and its body has no Google reason.
      for (const params of [{ status: 418 }, { status: 403 }, { reason: "rateLimitExceeded" }]) {
        expect((await setQuirks(fake, quirk("throttle", params, { scope: { modules: ["graph-calendar"] } }))).status, JSON.stringify(params)).toBe(400);
      }
    });
  });

  describe("calendar_write_rejected", () => {
    it("refuses an event create with 400 ErrorInvalidRecipients; updates go through", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, ALICE);
      const kept = await createEvent(fake, token, ev());
      await setQuirks(fake, quirk("calendar_write_rejected"));
      const res = await graph(fake, "POST", "/me/events", { token, body: ev({ attendees: [{ emailAddress: { address: "nobody@example.test" }, type: "required" }] }) });
      expect(res.status).toBe(400);
      expect(graphErrorCode(res)).toBe("ErrorInvalidRecipients");
      expect((await graph(fake, "PATCH", `/me/events/${kept.id}`, { token, body: { subject: "Renamed" } })).status).toBe(200);
      expect((await graph(fake, "GET", "/me/events", { token })).body.value).toHaveLength(1);
    });

    it("{status: 422, code, message}", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, ALICE);
      await setQuirks(fake, quirk("calendar_write_rejected", { status: 422, code: "UnprocessableEntity", message: "Nope." }));
      const res = await graph(fake, "POST", "/me/events", { token, body: ev() });
      expect(res.status).toBe(422);
      expect(res.body.error).toMatchObject({ code: "UnprocessableEntity", message: "Nope." });
    });

    it("refuses bad params", async () => {
      const fake = await makeFake();
      for (const params of [{ status: 500 }, { code: "" }, { other: 1 }]) {
        expect((await setQuirks(fake, quirk("calendar_write_rejected", params))).status, JSON.stringify(params)).toBe(400);
      }
    });
  });

  describe("msa_no_teams", () => {
    it("refuses an online-meeting create on a personal (MSA) mailbox with 400; a plain event is fine", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, CAROL);
      await setQuirks(fake, quirk("msa_no_teams"));
      const res = await graph(fake, "POST", "/me/events", { token, body: ev({ isOnlineMeeting: true, onlineMeetingProvider: "teamsForBusiness" }) });
      expect(res.status).toBe(400);
      expect(graphErrorCode(res)).toBe("BadRequest");
      expect((await graph(fake, "GET", "/me/events", { token })).body.value).toEqual([]);
      await createEvent(fake, token, ev());
    });

    it("leaves a work mailbox's Teams meeting alone, and spends no use on it", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, ALICE);
      await setQuirks(fake, quirk("msa_no_teams", undefined, { times: 1 }));
      const created = await createEvent(fake, token, ev({ isOnlineMeeting: true }));
      expect(created.isOnlineMeeting).toBe(true);
      expect((await control(fake, "GET", "/quirks")).body.active[0].fired).toBe(0);
    });

    it("{code, message}", async () => {
      const fake = await makeFake();
      const token = await tokenFor(fake, CAROL);
      await setQuirks(fake, quirk("msa_no_teams", { code: "ErrorInvalidRequest", message: "No Teams." }));
      const res = await graph(fake, "POST", "/me/events", { token, body: ev({ isOnlineMeeting: true }) });
      expect(res.status).toBe(400);
      expect(res.body.error).toMatchObject({ code: "ErrorInvalidRequest", message: "No Teams." });
    });
  });
});
