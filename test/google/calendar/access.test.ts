import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { ALICE, BOB, SCOPES, call, googleError, insert, ok, setup, timed, token } from "./helpers.ts";

describe("authentication and calendar access", () => {
  it("answers Google's 401 without a token and 403 without a calendar scope", async () => {
    const fake = await setup();
    const missing = await call(fake, null, "GET", "/calendars/primary/events");
    expect(missing.status).toBe(401);
    const gmail = await token(fake, ALICE, [SCOPES.gmailSend]);
    const res = await call(fake, gmail, "GET", "/calendars/primary/events");
    expect(res.status).toBe(403);
    expect(await res.json()).toMatchObject({ error: { code: 403, errors: [{ reason: "insufficientPermissions" }] } });
  });

  it("lets read-only scopes read but not write", async () => {
    const fake = await setup();
    for (const scope of [SCOPES.readonly, SCOPES.eventsReadonly]) {
      const t = await token(fake, ALICE, [scope]);
      expect((await call(fake, t, "GET", "/calendars/primary/events")).status).toBe(200);
      const write = await call(fake, t, "POST", "/calendars/primary/events", { body: timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z") });
      expect(write.status).toBe(403);
    }
  });

  it("lets calendar.events and calendar.events.owned write the caller's own calendar", async () => {
    const fake = await setup();
    for (const scope of [SCOPES.events, SCOPES.eventsOwned, SCOPES.calendar]) {
      const t = await token(fake, ALICE, [scope]);
      await insert(fake, t, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    }
  });

  it("hides another account's calendar as notFound", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const bobs = await insert(fake, b, timed("bob", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const cal = `/calendars/${encodeURIComponent(BOB)}`;
    const notFound = googleError(404, "notFound", "Not Found");
    for (const [method, path, body] of [
      ["GET", `${cal}/events`, undefined],
      ["POST", `${cal}/events`, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z")],
      ["GET", `${cal}/events/${bobs.id}`, undefined],
      ["PATCH", `${cal}/events/${bobs.id}`, { summary: "mine now" }],
      ["DELETE", `${cal}/events/${bobs.id}`, undefined],
      ["GET", `/calendars/${encodeURIComponent("nobody@example.test")}/events`, undefined],
    ] as const) {
      const res = await call(fake, a, method, path, body === undefined ? {} : { body });
      expect(res.status, `${method} ${path}`).toBe(404);
      expect(await res.json()).toEqual(notFound);
    }
    // Bob's own calendar is untouched.
    expect((await ok(call(fake, b, "GET", `/calendars/primary/events/${bobs.id}`))).summary).toBe("bob");
    // An event id from another calendar is not in Alice's.
    expect((await call(fake, a, "GET", `/calendars/primary/events/${bobs.id}`)).status).toBe(404);
  });

  it("answers a 501 for an unmodelled body field and endpoint", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const rec = await call(fake, a, "POST", "/calendars/primary/events", {
      // Daily and weekly rules are modelled (recurrence.test.ts); monthly isn't.
      body: {
        summary: "x",
        start: { dateTime: "2026-01-07T09:00:00Z", timeZone: "UTC" },
        end: { dateTime: "2026-01-07T10:00:00Z", timeZone: "UTC" },
        recurrence: ["RRULE:FREQ=MONTHLY"],
      },
    });
    expect(rec.status).toBe(501);
    expect(await rec.json()).toMatchObject({ error: "fake_unimplemented", kind: "body_field", field: "recurrence" });
    const att = await call(fake, a, "POST", "/calendars/primary/events", {
      body: timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { attendees: [{ email: "c@example.test", wat: 1 }] }),
    });
    expect(att.status).toBe(501);
    expect((await call(fake, a, "POST", "/calendars/primary/events/quickAdd", { query: { text: "x" } })).status).toBe(501);
  });

  it("is exported from the package entry point", () => {
    expect(pkg.googleCalendar.name).toBe("google.calendar");
    expect(typeof pkg.googleCalendarData).toBe("function");
  });
});
