import { describe, expect, it } from "vitest";
import { ALICE, BOB, call, control, googleError, insert, ok, setup, timed, token, type Json } from "./helpers.ts";

const quirk = (name: string, params?: unknown, extra: Record<string, unknown> = {}) => ({
  quirks: [{ name, ...(params === undefined ? {} : { params }), ...extra }],
});

async function setQuirks(fake: Parameters<typeof call>[0], body: unknown): Promise<Response> {
  return control(fake, "PUT", "/__fake/quirks", body);
}

const WEEK = { timeMin: "2026-01-05T00:00:00Z", timeMax: "2026-01-12T00:00:00Z", singleEvents: "true" };
const ev = () => timed("Planning", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z");

describe("google.calendar quirks", () => {
  it("lists sync_token_gone, throttle and calendar_write_rejected with what they reproduce", async () => {
    const fake = await setup();
    const state = await ok(control(fake, "GET", "/__fake/quirks"));
    for (const name of ["sync_token_gone", "throttle", "calendar_write_rejected"]) {
      const info = state.available.find((q: Json) => q.name === name && q.module === "google.calendar");
      expect(info, name).toBeDefined();
      expect(info.cites).not.toBe("");
    }
  });

  describe("sync_token_gone", () => {
    it("answers a sync token Google would serve with 410 fullSyncRequired; a full sync still works", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await insert(fake, a, ev());
      const full = await ok(call(fake, a, "GET", "/calendars/primary/events", { query: WEEK }));
      await ok(setQuirks(fake, quirk("sync_token_gone")));

      const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: full.nextSyncToken } });
      expect(res.status).toBe(410);
      expect(await res.json()).toEqual(googleError(410, "fullSyncRequired", "Sync token is no longer valid, a full sync is required."));

      // The full resync a client then runs is unaffected, and spends no use.
      const again = await ok(call(fake, a, "GET", "/calendars/primary/events", { query: WEEK }));
      expect(again.items).toHaveLength(1);
      const state = await ok(control(fake, "GET", "/__fake/quirks"));
      expect(state.active[0].fired).toBe(1);
    });

    it("applies per activation: times, and an account scope (the calendar's owner)", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      const b = await token(fake, BOB);
      const fa = await ok(call(fake, a, "GET", "/calendars/primary/events", { query: WEEK }));
      const fb = await ok(call(fake, b, "GET", "/calendars/primary/events", { query: WEEK }));
      await ok(setQuirks(fake, quirk("sync_token_gone", undefined, { times: 1, scope: { accounts: [ALICE] } })));

      await ok(call(fake, b, "GET", "/calendars/primary/events", { query: { syncToken: fb.nextSyncToken } }));
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: fa.nextSyncToken } })).status).toBe(410);
      // Used up: the same token is served again.
      await ok(call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: fa.nextSyncToken } }));
    });

    it("takes no params", async () => {
      const fake = await setup();
      expect((await setQuirks(fake, quirk("sync_token_gone", { ms: 1 }))).status).toBe(400);
    });
  });

  describe("throttle", () => {
    it("answers 429 rateLimitExceeded with Retry-After instead of the handler (default: every request)", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await ok(setQuirks(fake, quirk("throttle")));
      const res = await call(fake, a, "POST", "/calendars/primary/events", { body: ev() });
      expect(res.status).toBe(429);
      expect(res.headers.get("retry-after")).toBe("1");
      expect(await res.json()).toEqual(googleError(429, "rateLimitExceeded", "Rate Limit Exceeded", "usageLimits"));
      // Nothing was written.
      await ok(setQuirks(fake, {}));
      expect((await ok(call(fake, a, "GET", "/calendars/primary/events", { query: WEEK }))).items).toEqual([]);
    });

    it("{status: 503, retry_after}: Google's backendError", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await ok(setQuirks(fake, quirk("throttle", { status: 503, retry_after: 7 })));
      const res = await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK });
      expect(res.status).toBe(503);
      expect(res.headers.get("retry-after")).toBe("7");
      expect(await res.json()).toEqual(googleError(503, "backendError", "Backend Error"));
    });

    it("{status: 403}: Google's usual throttle, usageLimits/rateLimitExceeded", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await ok(setQuirks(fake, quirk("throttle", { status: 403 })));
      const res = await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK });
      expect(res.status).toBe(403);
      expect(res.headers.get("retry-after")).toBe("1");
      expect(await res.json()).toEqual(googleError(403, "rateLimitExceeded", "Rate Limit Exceeded", "usageLimits"));
    });

    it("{reason}: the usageLimits reason a 403 or 429 carries", async () => {
      const cases: [number, string, string][] = [
        [403, "userRateLimitExceeded", "User Rate Limit Exceeded"],
        [403, "quotaExceeded", "Calendar usage limits exceeded."],
        [403, "dailyLimitExceeded", "Daily Limit Exceeded"],
        [429, "userRateLimitExceeded", "User Rate Limit Exceeded"],
      ];
      for (const [status, reason, message] of cases) {
        const fake = await setup();
        const a = await token(fake, ALICE);
        await ok(setQuirks(fake, quirk("throttle", { status, reason })));
        const res = await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK });
        expect(res.status, reason).toBe(status);
        expect(await res.json(), reason).toEqual(googleError(status, reason, message, "usageLimits"));
      }
    });

    it("{n}: one burst of n requests, then requests go through", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await ok(setQuirks(fake, quirk("throttle", { n: 2 })));
      const statuses: number[] = [];
      for (let i = 0; i < 4; i++) statuses.push((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status);
      expect(statuses).toEqual([429, 429, 200, 200]);
    });

    it("{n, every}: a burst of n at the start of every cycle of `every` requests", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await ok(setQuirks(fake, quirk("throttle", { n: 1, every: 3 })));
      const statuses: number[] = [];
      for (let i = 0; i < 7; i++) statuses.push((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status);
      expect(statuses).toEqual([429, 200, 200, 429, 200, 200, 429]);
    });

    it("counts each activation on its own, and starts again when the quirks are set again", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      const body = { quirks: [{ name: "throttle", params: { n: 1, every: 2 } }] };
      await ok(setQuirks(fake, body));
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(429);
      await ok(setQuirks(fake, body));
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(429);
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(200);
    });

    it("scopes by the token's account, and by route", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      const b = await token(fake, BOB);
      await ok(setQuirks(fake, quirk("throttle", undefined, { scope: { accounts: [ALICE], routes: ["google.calendar/events.insert"] } })));
      expect((await call(fake, b, "POST", "/calendars/primary/events", { body: ev() })).status).toBe(200);
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(200);
      expect((await call(fake, a, "POST", "/calendars/primary/events", { body: ev() })).status).toBe(429);
      // A request without a valid token has no account: an account scope doesn't match it.
      expect((await call(fake, null, "POST", "/calendars/primary/events", { body: ev() })).status).toBe(401);
    });

    it("keeps going (and keeps its count) across a snapshot import", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      const snap = await ok(control(fake, "GET", "/__fake/snapshot"));
      await ok(setQuirks(fake, quirk("throttle", { n: 1, every: 2 })));
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(429);
      await ok(control(fake, "PUT", "/__fake/snapshot", snap));
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(200);
      expect((await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK })).status).toBe(429);
    });

    it("refuses bad params", async () => {
      const fake = await setup();
      for (const params of [{ status: 500 }, { reason: "nope" }, { reason: "" }, { status: 503, reason: "rateLimitExceeded" }, { n: 0 }, { n: 1.5 }, { every: 3 }, { n: 3, every: 3 }, { retry_after: -1 }, { other: 1 }, "x"]) {
        const res = await setQuirks(fake, quirk("throttle", params));
        expect(res.status, JSON.stringify(params)).toBe(400);
      }
    });
  });

  describe("calendar_write_rejected", () => {
    it("refuses an event insert with 400 (a refused attendee address); other writes go through", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      const kept = await insert(fake, a, ev());
      await ok(setQuirks(fake, quirk("calendar_write_rejected")));
      const res = await call(fake, a, "POST", "/calendars/primary/events", { body: { ...ev(), attendees: [{ email: "nobody@example.test" }] } });
      expect(res.status).toBe(400);
      expect(await res.json()).toEqual(googleError(400, "invalid", "Invalid attendee email."));
      await ok(call(fake, a, "PATCH", `/calendars/primary/events/${kept.id}`, { body: { summary: "renamed" } }));
      expect((await ok(call(fake, a, "GET", "/calendars/primary/events", { query: WEEK }))).items).toHaveLength(1);
    });

    it("{status: 422, reason, message}", async () => {
      const fake = await setup();
      const a = await token(fake, ALICE);
      await ok(setQuirks(fake, quirk("calendar_write_rejected", { status: 422, reason: "unprocessable", message: "Nope." })));
      const res = await call(fake, a, "POST", "/calendars/primary/events", { body: ev() });
      expect(res.status).toBe(422);
      expect(await res.json()).toEqual(googleError(422, "unprocessable", "Nope."));
    });

    it("refuses bad params", async () => {
      const fake = await setup();
      for (const params of [{ status: 409 }, { reason: "" }, { message: 3 }, { other: 1 }]) {
        expect((await setQuirks(fake, quirk("calendar_write_rejected", params))).status, JSON.stringify(params)).toBe(400);
      }
    });
  });
});
