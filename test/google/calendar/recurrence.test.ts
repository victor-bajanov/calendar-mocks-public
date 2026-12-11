import { describe, expect, it } from "vitest";
import { ALICE, call, control, googleError, insert, ok, seed, setup, token, type Json } from "./helpers.ts";

const SYD = "Australia/Sydney";
/** Weekly Mon/Wed 09:00-09:30 Sydney from Mon 5 Jan 2026 (22:00Z the day before). */
const STANDUP: Json = {
  summary: "Standup",
  start: { dateTime: "2026-01-05T09:00:00", timeZone: SYD },
  end: { dateTime: "2026-01-05T09:30:00", timeZone: SYD },
  recurrence: ["RRULE:FREQ=WEEKLY;BYDAY=MO,WE"],
};
const WEEK2 = { timeMin: "2026-01-11T13:00:00Z", timeMax: "2026-01-18T13:00:00Z" };

type Fake = Awaited<ReturnType<typeof setup>>;

async function list(fake: Fake, t: string, query: Record<string, string>): Promise<Json> {
  return ok(call(fake, t, "GET", "/calendars/primary/events", { query }));
}

async function syncAll(fake: Fake, t: string, syncToken: string, extra: Record<string, string> = {}): Promise<{ items: Json[]; next: string }> {
  const items: Json[] = [];
  let pageToken: string | undefined;
  for (;;) {
    const body = await list(fake, t, { syncToken, showDeleted: "true", ...extra, ...(pageToken ? { pageToken } : {}) });
    items.push(...body.items);
    pageToken = body.nextPageToken;
    if (!pageToken) return { items, next: body.nextSyncToken };
  }
}

describe("recurring events: the series", () => {
  it("stores the recurrence lines and hands them back on the master", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, { ...STANDUP, recurrence: ["RRULE:FREQ=WEEKLY;BYDAY=MO,WE", "EXDATE;TZID=Australia/Sydney:20260107T090000"] });
    expect(master.recurrence).toEqual(["RRULE:FREQ=WEEKLY;BYDAY=MO,WE", "EXDATE;TZID=Australia/Sydney:20260107T090000"]);
    expect(master.start).toEqual({ dateTime: "2026-01-05T09:00:00+11:00", timeZone: SYD });
    expect(master).not.toHaveProperty("recurringEventId");
    const got = await ok(call(fake, a, "GET", `/calendars/primary/events/${master.id}`));
    expect(got.recurrence).toEqual(master.recurrence);
  });

  it("expands instances with singleEvents=true: instance ids, recurringEventId, originalStartTime, no master", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const body = await list(fake, a, { ...WEEK2, singleEvents: "true", orderBy: "startTime" });
    expect(body.items.map((e: Json) => e.id)).toEqual([`${master.id}_20260111T220000Z`, `${master.id}_20260113T220000Z`]);
    const [mon] = body.items as Json[];
    expect(mon).toMatchObject({
      kind: "calendar#event",
      status: "confirmed",
      summary: "Standup",
      recurringEventId: master.id,
      originalStartTime: { dateTime: "2026-01-12T09:00:00+11:00", timeZone: SYD },
      start: { dateTime: "2026-01-12T09:00:00+11:00", timeZone: SYD },
      end: { dateTime: "2026-01-12T09:30:00+11:00", timeZone: SYD },
      iCalUID: master.iCalUID,
    });
    expect(mon).not.toHaveProperty("recurrence");
  });

  it("keeps the local time across a DST change", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ny = { ...STANDUP, start: { dateTime: "2026-03-06T09:00:00", timeZone: "America/New_York" }, end: { dateTime: "2026-03-06T10:00:00", timeZone: "America/New_York" }, recurrence: ["RRULE:FREQ=DAILY;COUNT=4"] };
    const master = await insert(fake, a, ny);
    const body = await list(fake, a, { timeMin: "2026-03-01T00:00:00Z", timeMax: "2026-04-01T00:00:00Z", singleEvents: "true", orderBy: "startTime" });
    expect(body.items.map((e: Json) => e.id)).toEqual([
      `${master.id}_20260306T140000Z`,
      `${master.id}_20260307T140000Z`,
      `${master.id}_20260308T130000Z`,
      `${master.id}_20260309T130000Z`,
    ]);
    expect(body.items.map((e: Json) => e.start.dateTime)).toEqual([
      "2026-03-06T09:00:00-05:00",
      "2026-03-07T09:00:00-05:00",
      "2026-03-08T09:00:00-04:00",
      "2026-03-09T09:00:00-04:00",
    ]);
  });

  it("names all-day instances by date", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, { summary: "Leave", start: { date: "2026-01-12" }, end: { date: "2026-01-13" }, recurrence: ["RRULE:FREQ=DAILY;COUNT=2"] });
    const body = await list(fake, a, { timeMin: "2026-01-01T00:00:00Z", timeMax: "2026-02-01T00:00:00Z", singleEvents: "true" });
    expect(body.items.map((e: Json) => [e.id, e.start, e.originalStartTime])).toEqual([
      [`${master.id}_20260112`, { date: "2026-01-12" }, { date: "2026-01-12" }],
      [`${master.id}_20260113`, { date: "2026-01-13" }, { date: "2026-01-13" }],
    ]);
  });

  it("leaves out EXDATEs", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, { ...STANDUP, recurrence: [...STANDUP.recurrence, "EXDATE;TZID=Australia/Sydney:20260114T090000"] });
    const body = await list(fake, a, { ...WEEK2, singleEvents: "true" });
    expect(body.items.map((e: Json) => e.id)).toEqual([`${master.id}_20260111T220000Z`]);
  });

  it("lists the master once with singleEvents=false, when any instance falls in the window", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, { ...STANDUP, recurrence: ["RRULE:FREQ=WEEKLY;BYDAY=MO,WE;COUNT=2"] });
    const inside = await list(fake, a, { timeMin: "2026-01-06T00:00:00Z", timeMax: "2026-01-07T00:00:00Z" });
    expect(inside.items.map((e: Json) => [e.id, e.recurrence])).toEqual([[master.id, ["RRULE:FREQ=WEEKLY;BYDAY=MO,WE;COUNT=2"]]]);
    expect((await list(fake, a, WEEK2)).items).toEqual([]);
  });

  it("counts instances for maxResults and pages through them", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, { ...STANDUP, recurrence: ["RRULE:FREQ=DAILY"] });
    const seen: string[] = [];
    let pageToken: string | undefined;
    let pages = 0;
    do {
      const body = await list(fake, a, { ...WEEK2, singleEvents: "true", orderBy: "startTime", maxResults: "3", ...(pageToken ? { pageToken } : {}) });
      expect(body.items.length).toBeLessThanOrEqual(3);
      seen.push(...body.items.map((e: Json) => e.id));
      pageToken = body.nextPageToken;
      pages++;
    } while (pageToken);
    expect(pages).toBe(3);
    expect(seen).toHaveLength(7);
    expect(seen[0]).toBe(`${master.id}_20260111T220000Z`);
  });

  it("refuses to expand an endless series without timeMax (501)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await insert(fake, a, { ...STANDUP, recurrence: ["RRULE:FREQ=DAILY"] });
    const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { singleEvents: "true" } });
    expect(res.status).toBe(501);
  });

  it("validates the recurrence: a zone for a timed series, a rule it can read; 501 for one it doesn't model", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const post = (body: Json) => call(fake, a, "POST", "/calendars/primary/events", { body });
    const noZone = await post({ summary: "x", start: { dateTime: "2026-01-05T09:00:00Z" }, end: { dateTime: "2026-01-05T10:00:00Z" }, recurrence: ["RRULE:FREQ=DAILY"] });
    expect(noZone.status).toBe(400);
    expect(await noZone.json()).toEqual(googleError(400, "required", "Missing time zone definition for start time."));
    const bad = await post({ ...STANDUP, recurrence: ["RRULE:FREQ=DAILY;COUNT=zero"] });
    expect(bad.status).toBe(400);
    expect(await bad.json()).toEqual(googleError(400, "invalid", "Invalid recurrence rule."));
    for (const lines of [["RRULE:FREQ=MONTHLY"], ["RRULE:FREQ=DAILY", "RDATE:20260110T090000Z"], ["RRULE:FREQ=DAILY", "RRULE:FREQ=WEEKLY"]]) {
      const res = await post({ ...STANDUP, recurrence: lines });
      expect(res.status, lines.join(" ")).toBe(501);
      expect(await res.json()).toMatchObject({ error: "fake_unimplemented", field: "recurrence" });
    }
  });

  it("seeds a recurring event", async () => {
    const fake = await setup();
    await seed(fake, { googleCalendar: { calendars: [{ account: ALICE, timeZone: SYD }], events: [{ calendar: ALICE, id: "series01", ...STANDUP }] } });
    const a = await token(fake, ALICE);
    const body = await list(fake, a, { ...WEEK2, singleEvents: "true" });
    expect(body.items.map((e: Json) => e.id)).toEqual(["series01_20260111T220000Z", "series01_20260113T220000Z"]);
  });
});

describe("recurring events: one instance", () => {
  it("gets an instance by its id; a time that isn't an instance is 404", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const got = await ok(call(fake, a, "GET", `/calendars/primary/events/${master.id}_20260113T220000Z`));
    expect(got).toMatchObject({ id: `${master.id}_20260113T220000Z`, recurringEventId: master.id, start: { dateTime: "2026-01-14T09:00:00+11:00" } });
    for (const id of [`${master.id}_20260114T220000Z`, `${master.id}_20260113T230000Z`, "nosuchseries_20260113T220000Z"]) {
      expect((await call(fake, a, "GET", `/calendars/primary/events/${id}`)).status, id).toBe(404);
    }
  });

  it("moves one instance (an exception) without touching the series", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const id = `${master.id}_20260111T220000Z`;
    const moved = await ok(
      call(fake, a, "PATCH", `/calendars/primary/events/${id}`, {
        body: { start: { dateTime: "2026-01-12T14:00:00+11:00" }, end: { dateTime: "2026-01-12T14:30:00+11:00" } },
      }),
    );
    expect(moved).toMatchObject({ id, recurringEventId: master.id, originalStartTime: { dateTime: "2026-01-12T09:00:00+11:00", timeZone: SYD }, start: { dateTime: "2026-01-12T14:00:00+11:00" } });
    const body = await list(fake, a, { ...WEEK2, singleEvents: "true", orderBy: "startTime" });
    expect(body.items.map((e: Json) => [e.id, e.start.dateTime])).toEqual([
      [id, "2026-01-12T14:00:00+11:00"],
      [`${master.id}_20260113T220000Z`, "2026-01-14T09:00:00+11:00"],
    ]);
    // singleEvents=false: the master and the exception, side by side.
    const raw = await list(fake, a, WEEK2);
    expect(raw.items.map((e: Json) => e.id).sort()).toEqual([master.id, id].sort());
    // A second patch of the exception updates it in place.
    const again = await ok(call(fake, a, "PATCH", `/calendars/primary/events/${id}`, { body: { summary: "Standup (late)" } }));
    expect(again).toMatchObject({ id, summary: "Standup (late)", start: { dateTime: "2026-01-12T14:00:00+11:00" } });
  });

  it("refuses recurrence on an instance (501)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const res = await call(fake, a, "PATCH", `/calendars/primary/events/${master.id}_20260111T220000Z`, { body: { recurrence: ["RRULE:FREQ=DAILY"] } });
    expect(res.status).toBe(501);
  });

  it("cancels one instance: gone from lists, 410 on a second delete", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const id = `${master.id}_20260113T220000Z`;
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${id}`), 204);
    expect((await list(fake, a, { ...WEEK2, singleEvents: "true" })).items.map((e: Json) => e.id)).toEqual([`${master.id}_20260111T220000Z`]);
    const deleted = await list(fake, a, { ...WEEK2, singleEvents: "true", showDeleted: "true" });
    expect(deleted.items.find((e: Json) => e.id === id)).toMatchObject({ status: "cancelled", recurringEventId: master.id });
    expect((await call(fake, a, "DELETE", `/calendars/primary/events/${id}`)).status).toBe(410);
    expect(await ok(call(fake, a, "GET", `/calendars/primary/events/${id}`))).toMatchObject({ status: "cancelled" });
  });

  it("deleting the master cancels the series and its exceptions", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const id = `${master.id}_20260111T220000Z`;
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${id}`, { body: { summary: "moved" } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${master.id}`), 204);
    expect((await list(fake, a, { ...WEEK2, singleEvents: "true" })).items).toEqual([]);
    expect(await ok(call(fake, a, "GET", `/calendars/primary/events/${id}`))).toMatchObject({ status: "cancelled" });
  });
});

describe("recurring events: incremental sync", () => {
  it("reports an instance change, an instance cancellation and a series edit", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    const full = await list(fake, a, { ...WEEK2, singleEvents: "true", showDeleted: "false" });

    const moved = `${master.id}_20260111T220000Z`;
    const cancelled = `${master.id}_20260113T220000Z`;
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${moved}`, { body: { start: { dateTime: "2026-01-12T14:00:00+11:00" }, end: { dateTime: "2026-01-12T14:30:00+11:00" } } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${cancelled}`), 204);
    const delta = await syncAll(fake, a, full.nextSyncToken);
    expect(delta.items.map((e: Json) => [e.id, e.status, e.recurringEventId])).toEqual([
      [moved, "confirmed", master.id],
      [cancelled, "cancelled", master.id],
    ]);
    expect(delta.items[1]!.originalStartTime).toEqual({ dateTime: "2026-01-14T09:00:00+11:00", timeZone: SYD });

    // A series edit comes back as the master (singleEvents=false), recurrence and all.
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${master.id}`, { body: { summary: "Daily sync" } }));
    const series = await syncAll(fake, a, delta.next);
    expect(series.items.map((e: Json) => [e.id, e.summary, e.recurrence])).toEqual([[master.id, "Daily sync", STANDUP.recurrence]]);
    // ...and the next full list shows the new summary on the instances it didn't override.
    const after = await list(fake, a, { timeMin: WEEK2.timeMin, timeMax: "2026-01-20T13:00:00Z", singleEvents: "true", orderBy: "startTime" });
    expect(after.items.map((e: Json) => [e.id, e.summary])).toEqual([
      [moved, "Standup"],
      [`${master.id}_20260118T220000Z`, "Daily sync"],
    ]);
  });

  it("refuses to expand a changed series in an incremental round with singleEvents=true (501)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const first = await list(fake, a, { ...WEEK2, singleEvents: "true" });
    await insert(fake, a, STANDUP);
    const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: first.nextSyncToken, singleEvents: "true" } });
    expect(res.status).toBe(501);
  });
});

describe("recurring events: free/busy", () => {
  it("counts every instance as busy, at its own time, and skips a cancelled one", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${master.id}_20260111T220000Z`, { body: { start: { dateTime: "2026-01-12T14:00:00+11:00" }, end: { dateTime: "2026-01-12T14:30:00+11:00" } } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${master.id}_20260113T220000Z`), 204);
    const body = await ok(call(fake, a, "POST", "/freeBusy", { body: { timeMin: "2026-01-04T13:00:00Z", timeMax: "2026-01-18T13:00:00Z", items: [{ id: ALICE }] } }));
    expect(body.calendars[ALICE].busy).toEqual([
      { start: "2026-01-04T22:00:00Z", end: "2026-01-04T22:30:00Z" },
      { start: "2026-01-06T22:00:00Z", end: "2026-01-06T22:30:00Z" },
      { start: "2026-01-12T03:00:00Z", end: "2026-01-12T03:30:00Z" },
    ]);
  });
});

describe("recurring events: snapshots", () => {
  it("keep a series, its exceptions and cancelled instances across export and import", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${master.id}_20260111T220000Z`, { body: { summary: "moved" } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${master.id}_20260113T220000Z`), 204);
    const before = await list(fake, a, { ...WEEK2, singleEvents: "true", showDeleted: "true" });
    const snap = await ok(control(fake, "GET", "/__fake/snapshot"));
    const other = await setup();
    await ok(control(other, "PUT", "/__fake/snapshot", snap));
    const after = await list(other, await token(other, ALICE), { ...WEEK2, singleEvents: "true", showDeleted: "true" });
    expect(after.items.map((e: Json) => [e.id, e.status, e.summary])).toEqual(before.items.map((e: Json) => [e.id, e.status, e.summary]));
    expect(after.items).toHaveLength(2);
  });
});

describe("recurring events: series changes and stored instances", () => {
  const AT_TEN = { start: { dateTime: "2026-01-05T10:00:00", timeZone: SYD }, end: { dateTime: "2026-01-05T10:30:00", timeZone: SYD } };

  it("refuses to move a series that has stored instances (501), leaving it as it was", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${master.id}_20260111T220000Z`, { body: { summary: "moved" } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${master.id}_20260113T220000Z`), 204);
    const before = await list(fake, a, { ...WEEK2, singleEvents: "true" });
    const res = await call(fake, a, "PATCH", `/calendars/primary/events/${master.id}`, { body: AT_TEN });
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ error: "fake_unimplemented", field: "recurrence" });
    expect((await list(fake, a, { ...WEEK2, singleEvents: "true" })).items).toEqual(before.items);
  });

  it("refuses to drop the recurrence of a series that has stored instances (501)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${master.id}_20260111T220000Z`, { body: { summary: "moved" } }));
    const { recurrence: _r, ...single } = STANDUP;
    const res = await call(fake, a, "PUT", `/calendars/primary/events/${master.id}`, { body: single });
    expect(res.status).toBe(501);
  });

  it("moves a series without stored instances: every instance at the new time, under new ids", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, STANDUP);
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${master.id}`, { body: AT_TEN }));
    const body = await list(fake, a, { ...WEEK2, singleEvents: "true", orderBy: "startTime" });
    expect(body.items.map((e: Json) => e.id)).toEqual([`${master.id}_20260111T230000Z`, `${master.id}_20260113T230000Z`]);
  });
});

describe("recurring events: instance id forms", () => {
  it("answers 404 for an instance id in the other form (date on a timed series, date-time on an all-day one)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const timedSeries = await insert(fake, a, STANDUP);
    const allDay = await insert(fake, a, { summary: "Leave", start: { date: "2026-01-12" }, end: { date: "2026-01-13" }, recurrence: ["RRULE:FREQ=DAILY;COUNT=2"] });
    expect((await call(fake, a, "GET", `/calendars/primary/events/${timedSeries.id}_20260112`)).status).toBe(404);
    expect((await call(fake, a, "GET", `/calendars/primary/events/${allDay.id}_20260112T000000Z`)).status).toBe(404);
    expect((await call(fake, a, "GET", `/calendars/primary/events/${allDay.id}_20260112`)).status).toBe(200);
  });
});

describe("recurring events: a long series without timeMax", () => {
  it("lists the master of a far-ending series with timeMin only", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const master = await insert(fake, a, { ...STANDUP, recurrence: ["RRULE:FREQ=DAILY;UNTIL=29991231"] });
    const body = await list(fake, a, { timeMin: "2026-01-11T13:00:00Z" });
    expect(body.items.map((e: Json) => e.id)).toEqual([master.id]);
  });
});
