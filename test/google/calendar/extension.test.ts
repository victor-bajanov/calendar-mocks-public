import { describe, expect, it } from "vitest";
import { createFake, defineModule, type Fake } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { googleCalendar, googleCalendarData, type CalendarChange, type CalendarRole } from "../../../src/google/calendar/index.ts";
import { ALICE, BOB, START, call, googleError, insert, ok, seed, timed, token } from "./helpers.ts";

/** A stand-in for a later sharing module: grants `role` on Bob's calendar to Alice. */
function setupWithRule(role: CalendarRole, changes: CalendarChange[] = []): Promise<Fake> {
  const sharing = defineModule({
    name: "test.sharing",
    setup(ctx) {
      const data = googleCalendarData(ctx);
      data.addAccessRule((viewer, calendar) => (viewer.address === ALICE && data.calendarId(calendar) === BOB ? role : null));
      data.onChange((change) => void changes.push(change));
    },
  });
  const fake = createFake({ seed: "g2", clock: { realNow: () => START, startAt: START }, modules: [googleOAuth, googleCalendar, sharing] });
  return seed(fake, {
    googleOAuth: {
      clients: [{ clientId: "client-web", clientSecret: "s", type: "web", redirectUris: ["https://app.example.test/cb"] }],
      accounts: [{ email: ALICE }, { email: BOB }],
    },
  }).then(() => fake);
}

describe("extension points", () => {
  it("an access rule makes another calendar readable, not writable", async () => {
    const fake = await setupWithRule("reader");
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const ev = await insert(fake, b, timed("bob's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const cal = `/calendars/${encodeURIComponent(BOB)}`;
    const listed = await ok(call(fake, a, "GET", `${cal}/events`));
    expect(listed.accessRole).toBe("reader");
    expect(listed.items.map((e: { id: string }) => e.id)).toEqual([ev.id]);
    const got = await ok(call(fake, a, "GET", `${cal}/events/${ev.id}`));
    // `self` is relative to the calendar the copy appears on, not the reader.
    expect(got.organizer).toEqual({ email: BOB, self: true });
    const write = await call(fake, a, "PATCH", `${cal}/events/${ev.id}`, { body: { summary: "x" } });
    expect(write.status).toBe(403);
    expect(await write.json()).toEqual(googleError(403, "requiredAccessLevel", "You need to have writer access to this calendar.", "calendar"));
    const fb = await ok(call(fake, a, "POST", "/freeBusy", { body: { timeMin: "2026-01-07T00:00:00Z", timeMax: "2026-01-08T00:00:00Z", items: [{ id: BOB }] } }));
    expect(fb.calendars[BOB]).toEqual({ busy: [{ start: "2026-01-07T09:00:00Z", end: "2026-01-07T10:00:00Z" }] });
  });

  it("a writer rule allows writes; calendar.events.owned still doesn't reach a calendar the caller doesn't own", async () => {
    const fake = await setupWithRule("writer");
    const a = await token(fake, ALICE);
    const created = await insert(fake, a, timed("by alice", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"), BOB);
    expect(created.organizer).toEqual({ email: BOB, self: true });
    expect(created.creator).toEqual({ email: ALICE });
    const owned = await token(fake, ALICE, ["https://www.googleapis.com/auth/calendar.events.owned"]);
    expect((await call(fake, owned, "GET", `/calendars/${encodeURIComponent(BOB)}/events`)).status).toBe(404);
  });

  it("a freeBusyReader rule answers free/busy only", async () => {
    const fake = await setupWithRule("freeBusyReader");
    const a = await token(fake, ALICE);
    expect((await call(fake, a, "GET", `/calendars/${encodeURIComponent(BOB)}/events`)).status).toBe(404);
    const fb = await ok(call(fake, a, "POST", "/freeBusy", { body: { timeMin: "2026-01-07T00:00:00Z", timeMax: "2026-01-08T00:00:00Z", items: [{ id: BOB }] } }));
    expect(fb.calendars[BOB]).toEqual({ busy: [] });
  });

  it("change listeners hear every write after it is stored", async () => {
    const changes: CalendarChange[] = [];
    const fake = await setupWithRule("reader", changes);
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { colorId: "2" }, query: { sendUpdates: "all" } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${ev.id}`), 204);
    expect(changes.map((c) => [c.calendarId, c.eventId, c.kind, c.sendUpdates])).toEqual([
      [ALICE, ev.id, "create", null],
      [ALICE, ev.id, "update", "all"],
      [ALICE, ev.id, "delete", null],
    ]);
  });

  it("sync tokens survive a snapshot export and import", async () => {
    const fake = await setupWithRule("reader");
    const a = await token(fake, ALICE);
    const full = await ok(call(fake, a, "GET", "/calendars/primary/events"));
    const snap = fake.exportSnapshot();
    const ev = await insert(fake, a, timed("after", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    fake.importSnapshot(snap);
    await insert(fake, a, timed("again", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const delta = await ok(call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: full.nextSyncToken } }));
    expect(delta.items.map((e: { summary: string }) => e.summary)).toEqual(["again"]);
    expect(delta.items[0].id).toBe(ev.id);
  });
});
