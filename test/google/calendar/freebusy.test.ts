import { describe, expect, it } from "vitest";
import { ALICE, BOB, SCOPES, call, insert, ok, setup, timed, token } from "./helpers.ts";

const WINDOW = { timeMin: "2026-01-07T00:00:00Z", timeMax: "2026-01-08T00:00:00Z" };

describe("freeBusy.query", () => {
  it("answers the caller's own busy time, merged and clipped to the window", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await insert(fake, a, timed("early", "2026-01-06T23:00:00Z", "2026-01-07T01:00:00Z"));
    await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await insert(fake, a, timed("overlap", "2026-01-07T09:30:00Z", "2026-01-07T11:00:00Z"));
    await insert(fake, a, timed("free", "2026-01-07T13:00:00Z", "2026-01-07T14:00:00Z", { transparency: "transparent" }));
    const gone = await insert(fake, a, timed("gone", "2026-01-07T15:00:00Z", "2026-01-07T16:00:00Z"));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${gone.id}`), 204);
    await insert(fake, a, timed("declined", "2026-01-07T17:00:00Z", "2026-01-07T18:00:00Z", { attendees: [{ email: ALICE, responseStatus: "declined" }] }));
    await insert(fake, a, timed("later", "2026-01-09T09:00:00Z", "2026-01-09T10:00:00Z"));

    const body = await ok(call(fake, a, "POST", "/freeBusy", { body: { ...WINDOW, items: [{ id: ALICE }, { id: "primary" }] } }));
    const busy = [
      { start: "2026-01-07T00:00:00Z", end: "2026-01-07T01:00:00Z" },
      { start: "2026-01-07T09:00:00Z", end: "2026-01-07T11:00:00Z" },
    ];
    expect(body).toEqual({
      kind: "calendar#freeBusy",
      timeMin: "2026-01-07T00:00:00.000Z",
      timeMax: "2026-01-08T00:00:00.000Z",
      calendars: { [ALICE]: { busy }, primary: { busy } },
    });
  });

  it("reports a calendar the caller can't see as notFound", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await insert(fake, b, timed("bob's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const body = await ok(call(fake, a, "POST", "/freeBusy", { body: { ...WINDOW, items: [{ id: BOB }, { id: "nobody@example.test" }] } }));
    expect(body.calendars).toEqual({
      [BOB]: { errors: [{ domain: "global", reason: "notFound" }], busy: [] },
      "nobody@example.test": { errors: [{ domain: "global", reason: "notFound" }], busy: [] },
    });
  });

  it("formats in the requested time zone", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const body = await ok(call(fake, a, "POST", "/freeBusy", { body: { ...WINDOW, timeZone: "Australia/Sydney", items: [{ id: ALICE }] } }));
    expect(body.calendars[ALICE].busy).toEqual([{ start: "2026-01-07T20:00:00+11:00", end: "2026-01-07T21:00:00+11:00" }]);
  });

  it("takes the freebusy scope and refuses an events-only token", async () => {
    const fake = await setup();
    const fb = await token(fake, ALICE, [SCOPES.freebusy]);
    expect((await call(fake, fb, "POST", "/freeBusy", { body: { ...WINDOW, items: [{ id: ALICE }] } })).status).toBe(200);
    const ev = await token(fake, ALICE, [SCOPES.events]);
    expect((await call(fake, ev, "POST", "/freeBusy", { body: { ...WINDOW, items: [{ id: ALICE }] } })).status).toBe(403);
  });

  it("validates the request", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    expect((await call(fake, a, "POST", "/freeBusy", { body: { timeMax: WINDOW.timeMax, items: [] } })).status).toBe(400);
    expect((await call(fake, a, "POST", "/freeBusy", { body: { timeMin: WINDOW.timeMax, timeMax: WINDOW.timeMin, items: [] } })).status).toBe(400);
    const unmodelled = await call(fake, a, "POST", "/freeBusy", { body: { ...WINDOW, items: [], groupExpansionMax: 5 } });
    expect(unmodelled.status).toBe(501);
  });
});
