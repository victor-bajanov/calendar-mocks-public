import { describe, expect, it } from "vitest";
import type { Fake } from "../../../src/index.ts";
import { control, createEvent, graph, graphErrorCode, makeFake, tokenFor } from "./helpers.ts";

const SYD = "Australia/Sydney";
/** Weekly Mon/Wed 09:00-09:30 Sydney from Mon 5 Jan 2026 (22:00Z the day before). */
const STANDUP = {
  subject: "Standup",
  start: { dateTime: "2026-01-05T09:00:00", timeZone: SYD },
  end: { dateTime: "2026-01-05T09:30:00", timeZone: SYD },
  recurrence: {
    pattern: { type: "weekly", interval: 1, daysOfWeek: ["monday", "wednesday"], firstDayOfWeek: "monday" },
    range: { type: "noEnd", startDate: "2026-01-05" },
  },
};
const WEEK2 = "startDateTime=2026-01-11T13:00:00Z&endDateTime=2026-01-18T13:00:00Z";

async function setup() {
  const fake = await makeFake();
  const token = await tokenFor(fake, "alice@contoso.test");
  return { fake, token };
}

async function view(fake: Fake, token: string, window = WEEK2, extra = ""): Promise<any[]> {
  const res = await graph(fake, "GET", `/me/calendarView?${window}${extra}`, { token });
  expect(res.status).toBe(200);
  return res.body.value;
}

async function round(fake: Fake, token: string, first: string) {
  const items: any[] = [];
  let url: string | undefined = first;
  let deltaLink = "";
  while (url) {
    const res = await graph(fake, "GET", url, { token });
    expect(res.status, JSON.stringify(res.body)).toBe(200);
    items.push(...res.body.value);
    url = res.body["@odata.nextLink"];
    deltaLink = res.body["@odata.deltaLink"] ?? deltaLink;
  }
  return { items, deltaLink };
}

describe("recurring events: the series", () => {
  it("creates a series master with its recurrence, in its own time zone", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    expect(master).toMatchObject({
      type: "seriesMaster",
      seriesMasterId: null,
      originalStartTimeZone: SYD,
      originalEndTimeZone: SYD,
      start: { dateTime: "2026-01-04T22:00:00.0000000", timeZone: "UTC" },
      recurrence: {
        pattern: { type: "weekly", interval: 1, month: 0, dayOfMonth: 0, daysOfWeek: ["monday", "wednesday"], firstDayOfWeek: "monday", index: "first" },
        range: { type: "noEnd", startDate: "2026-01-05", endDate: "0001-01-01", recurrenceTimeZone: SYD, numberOfOccurrences: 0 },
      },
    });
    const got = await graph(fake, "GET", `/me/events/${encodeURIComponent(master.id)}`, { token });
    expect(got.body.recurrence).toEqual(master.recurrence);
  });

  it("expands occurrences in calendarView: own ids and iCalUIds, type, seriesMasterId; never the master", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const items = await view(fake, token);
    expect(items.map((e) => e.start.dateTime)).toEqual(["2026-01-11T22:00:00.0000000", "2026-01-13T22:00:00.0000000"]);
    for (const e of items) {
      expect(e).toMatchObject({ type: "occurrence", seriesMasterId: master.id, recurrence: null, subject: "Standup", uid: master.iCalUId });
      expect(e.id).not.toBe(master.id);
      expect(e.iCalUId).not.toBe(master.iCalUId);
    }
    expect(new Set(items.map((e) => e.id)).size).toBe(2);
    expect(new Set(items.map((e) => e.iCalUId)).size).toBe(2);
    // An occurrence's id reads back the same occurrence.
    const one = await graph(fake, "GET", `/me/events/${encodeURIComponent(items[1].id)}`, { token });
    expect(one.body).toMatchObject({ id: items[1].id, type: "occurrence", start: items[1].start });
  });

  it("keeps the local time across a DST change", async () => {
    const { fake, token } = await setup();
    const ny = "America/New_York";
    await createEvent(fake, token, {
      subject: "Daily",
      start: { dateTime: "2026-03-06T09:00:00", timeZone: ny },
      end: { dateTime: "2026-03-06T10:00:00", timeZone: ny },
      recurrence: { pattern: { type: "daily", interval: 1 }, range: { type: "numbered", startDate: "2026-03-06", numberOfOccurrences: 4 } },
    });
    const items = await view(fake, token, "startDateTime=2026-03-01T00:00:00Z&endDateTime=2026-04-01T00:00:00Z");
    expect(items.map((e) => e.start.dateTime)).toEqual([
      "2026-03-06T14:00:00.0000000",
      "2026-03-07T14:00:00.0000000",
      "2026-03-08T13:00:00.0000000",
      "2026-03-09T13:00:00.0000000",
    ]);
  });

  it("ends at the range's end date, inclusive", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, { ...STANDUP, recurrence: { ...STANDUP.recurrence, range: { type: "endDate", startDate: "2026-01-05", endDate: "2026-01-12" } } });
    expect((await view(fake, token, "startDateTime=2026-01-01T00:00:00Z&endDateTime=2026-02-01T00:00:00Z")).map((e) => e.start.dateTime)).toEqual([
      "2026-01-04T22:00:00.0000000",
      "2026-01-06T22:00:00.0000000",
      "2026-01-11T22:00:00.0000000",
    ]);
  });

  it("counts occurrences for $top paging", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, { ...STANDUP, recurrence: { pattern: { type: "daily", interval: 1 }, range: { type: "noEnd", startDate: "2026-01-05" } } });
    const seen: string[] = [];
    let url: string | undefined = `/me/calendarView?${WEEK2}&$top=3`;
    let pages = 0;
    while (url) {
      const res = await graph(fake, "GET", url, { token });
      expect(res.body.value.length).toBeLessThanOrEqual(3);
      seen.push(...res.body.value.map((e: any) => e.id));
      url = res.body["@odata.nextLink"];
      pages++;
    }
    expect(pages).toBe(3);
    expect(new Set(seen).size).toBe(7);
  });

  it("lists the master, not its occurrences, on /events", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const occ = (await view(fake, token))[0];
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(occ.id)}`, { token, body: { subject: "moved" } });
    const res = await graph(fake, "GET", "/me/events", { token });
    expect(res.body.value.map((e: any) => [e.id, e.type])).toEqual([[master.id, "seriesMaster"]]);
  });

  it("validates the recurrence: 400 for a malformed one, 501 for a pattern or zone it doesn't model", async () => {
    const { fake, token } = await setup();
    const post = (body: unknown) => graph(fake, "POST", "/me/events", { token, body });
    const noDays = await post({ ...STANDUP, recurrence: { ...STANDUP.recurrence, pattern: { type: "weekly", interval: 1 } } });
    expect(noDays.status).toBe(400);
    expect(graphErrorCode(noDays)).toBe("ErrorInvalidRequest");
    const noRange = await post({ ...STANDUP, recurrence: { pattern: STANDUP.recurrence.pattern } });
    expect(noRange.status).toBe(400);
    for (const recurrence of [
      { ...STANDUP.recurrence, pattern: { type: "absoluteMonthly", interval: 1, dayOfMonth: 5 } },
      { ...STANDUP.recurrence, range: { type: "noEnd", startDate: "2026-01-06" } },
      { ...STANDUP.recurrence, range: { type: "noEnd", startDate: "2026-01-05", recurrenceTimeZone: "Europe/London" } },
    ]) {
      const res = await post({ ...STANDUP, recurrence });
      expect(res.status, JSON.stringify(recurrence)).toBe(501);
      expect(res.body).toMatchObject({ error: "fake_unimplemented", field: "recurrence" });
    }
    const windows = await post({ ...STANDUP, start: { dateTime: "2026-01-05T09:00:00", timeZone: "AUS Eastern Standard Time" } });
    expect(windows.status).toBe(501);
  });

  it("seeds a series", async () => {
    const fake = await makeFake();
    const seeded = await control(fake, "POST", "/seed", { graphCalendar: { events: [{ mailbox: "alice@contoso.test", ...STANDUP }] } });
    expect(seeded.status).toBe(200);
    const token = await tokenFor(fake, "alice@contoso.test");
    expect(await view(fake, token)).toHaveLength(2);
  });
});

describe("recurring events: one occurrence", () => {
  it("moves one occurrence (an exception) and leaves the rest", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const [mon, wed] = await view(fake, token);
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(mon.id)}`, {
      token,
      body: { start: { dateTime: "2026-01-12T03:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-12T03:30:00", timeZone: "UTC" } },
    });
    expect(res.status).toBe(200);
    expect(res.body).toMatchObject({ id: mon.id, type: "exception", seriesMasterId: master.id, iCalUId: mon.iCalUId, start: { dateTime: "2026-01-12T03:00:00.0000000" } });
    const items = await view(fake, token);
    expect(items.map((e) => [e.id, e.type, e.start.dateTime])).toEqual([
      [mon.id, "exception", "2026-01-12T03:00:00.0000000"],
      [wed.id, "occurrence", "2026-01-13T22:00:00.0000000"],
    ]);
    const bad = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(wed.id)}`, { token, body: { recurrence: STANDUP.recurrence } });
    expect(bad.status).toBe(501);
  });

  it("deletes one occurrence", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, STANDUP);
    const [mon, wed] = await view(fake, token);
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(wed.id)}`, { token })).status).toBe(204);
    expect((await view(fake, token)).map((e) => e.id)).toEqual([mon.id]);
    expect((await graph(fake, "GET", `/me/events/${encodeURIComponent(wed.id)}`, { token })).status).toBe(404);
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(wed.id)}`, { token })).status).toBe(404);
  });

  it("deleting the master removes every occurrence and exception", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const [mon] = await view(fake, token);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(mon.id)}`, { token, body: { subject: "moved" } });
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(master.id)}`, { token })).status).toBe(204);
    expect(await view(fake, token)).toEqual([]);
    expect((await graph(fake, "GET", `/me/events/${encodeURIComponent(mon.id)}`, { token })).status).toBe(404);
  });
});

describe("recurring events: calendarView/delta", () => {
  it("expands occurrences and reports an occurrence change, a cancellation and a series edit", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, STANDUP);
    const first = await round(fake, token, `/me/calendarView/delta?${WEEK2}`);
    expect(first.items.map((e) => e.type)).toEqual(["occurrence", "occurrence"]);
    const [mon, wed] = first.items;

    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(mon.id)}`, { token, body: { start: { dateTime: "2026-01-12T03:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-12T03:30:00", timeZone: "UTC" } } });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(wed.id)}`, { token });
    const second = await round(fake, token, first.deltaLink);
    expect(second.items.map((e) => [e.id, e.type ?? null, e["@removed"] ?? null])).toEqual([
      [mon.id, "exception", null],
      [wed.id, null, { reason: "deleted" }],
    ]);

    const master = first.items[0].seriesMasterId;
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master)}`, { token, body: { subject: "Daily sync" } });
    const third = await round(fake, token, second.deltaLink);
    // The exception keeps its own subject; the cancelled occurrence stays gone.
    expect(third.items).toEqual([]);
  });

  it("moves every occurrence of a series without exceptions when the series moves", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const first = await round(fake, token, `/me/calendarView/delta?${WEEK2}`);
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, {
      token,
      body: { start: { dateTime: "2026-01-05T10:00:00", timeZone: SYD }, end: { dateTime: "2026-01-05T10:30:00", timeZone: SYD } },
    });
    expect(res.status).toBe(200);
    const moved = ["2026-01-11T23:00:00.0000000", "2026-01-13T23:00:00.0000000"];
    const second = await round(fake, token, first.deltaLink);
    expect(second.items.map((e) => e.start.dateTime)).toEqual(moved);
    expect((await view(fake, token)).map((e) => e.start.dateTime)).toEqual(moved);
  });

  it("reports the occurrences a series edit changes, and removes those a deleted series had", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const first = await round(fake, token, `/me/calendarView/delta?${WEEK2}`);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, { token, body: { subject: "Daily sync" } });
    const second = await round(fake, token, first.deltaLink);
    expect(second.items.map((e) => [e.id, e.subject])).toEqual(first.items.map((e) => [e.id, "Daily sync"]));
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(master.id)}`, { token });
    const third = await round(fake, token, second.deltaLink);
    expect(third.items.map((e) => [e.id, e["@removed"]])).toEqual(first.items.map((e) => [e.id, { reason: "deleted" }]));
  });
});

describe("recurring events: snapshots", () => {
  it("keep a series, its exceptions and deleted occurrences across export and import", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, STANDUP);
    const [mon, wed] = await view(fake, token);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(mon.id)}`, { token, body: { subject: "moved" } });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(wed.id)}`, { token });
    const snap = await control(fake, "GET", "/snapshot");
    expect(snap.status).toBe(200);
    const other = await makeFake();
    expect((await control(other, "PUT", "/snapshot", snap.body)).status).toBe(200);
    const items = await view(other, await tokenFor(other, "alice@contoso.test"));
    expect(items.map((e) => [e.id, e.type, e.subject])).toEqual([[mon.id, "exception", "moved"]]);
  });
});

describe("recurring events: series changes and stored occurrences", () => {
  const AT_TEN = { start: { dateTime: "2026-01-05T10:00:00", timeZone: SYD }, end: { dateTime: "2026-01-05T10:30:00", timeZone: SYD } };

  async function withChanged(change: "exception" | "deleted") {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const [mon] = await view(fake, token);
    if (change === "exception") await graph(fake, "PATCH", `/me/events/${encodeURIComponent(mon.id)}`, { token, body: { subject: "moved" } });
    else await graph(fake, "DELETE", `/me/events/${encodeURIComponent(mon.id)}`, { token });
    return { fake, token, master, before: await view(fake, token) };
  }

  it("refuses to move a series that has an exception (501), leaving it as it was", async () => {
    const { fake, token, master, before } = await withChanged("exception");
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, { token, body: AT_TEN });
    expect(res.status).toBe(501);
    expect(res.body).toMatchObject({ error: "fake_unimplemented", field: "recurrence" });
    expect(await view(fake, token)).toEqual(before);
  });

  it("refuses to change the pattern of a series that has an exception (501)", async () => {
    const { fake, token, master } = await withChanged("exception");
    const recurrence = { ...STANDUP.recurrence, pattern: { ...STANDUP.recurrence.pattern, daysOfWeek: ["monday"] } };
    expect((await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, { token, body: { recurrence } })).status).toBe(501);
  });

  it("refuses to move a series that has a deleted occurrence (501)", async () => {
    const { fake, token, master } = await withChanged("deleted");
    expect((await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, { token, body: AT_TEN })).status).toBe(501);
  });

  it("refuses recurrence: null on a series master (501)", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, { token, body: { recurrence: null } });
    expect(res.status).toBe(501);
  });
});

describe("recurring events: a series whose first occurrence was deleted", () => {
  it("still takes a PATCH that restates its start", async () => {
    const { fake, token } = await setup();
    const master = await createEvent(fake, token, STANDUP);
    const [first] = await view(fake, token, "startDateTime=2026-01-04T00:00:00Z&endDateTime=2026-01-05T00:00:00Z");
    expect(first.start.dateTime).toBe("2026-01-04T22:00:00.0000000");
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(first.id)}`, { token })).status).toBe(204);
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(master.id)}`, { token, body: { subject: "Renamed", start: STANDUP.start, end: STANDUP.end } });
    expect(res.status, JSON.stringify(res.body)).toBe(200);
  });
});

describe("recurring events: seeded iCalUIds", () => {
  it("refuses a series seeded with an iCalUId too short to carry occurrence dates", async () => {
    const fake = await makeFake();
    const res = await control(fake, "POST", "/seed", { graphCalendar: { events: [{ mailbox: "alice@contoso.test", iCalUId: "short-uid", ...STANDUP }] } });
    expect(res.status).toBeGreaterThanOrEqual(400);
    expect(JSON.stringify(res.body)).toMatch(/iCalUId/);
    const ok = await control(fake, "POST", "/seed", {
      graphCalendar: { events: [{ mailbox: "alice@contoso.test", iCalUId: "040000008200E00074C5B7101A82E00800000000AA", ...STANDUP }] },
    });
    expect(ok.status).toBe(200);
  });

  it("refuses to make a series of an event seeded with a short iCalUId (501)", async () => {
    const fake = await makeFake();
    const { recurrence, ...single } = STANDUP;
    expect((await control(fake, "POST", "/seed", { graphCalendar: { events: [{ mailbox: "alice@contoso.test", iCalUId: "short-uid", ...single }] } })).status).toBe(200);
    const token = await tokenFor(fake, "alice@contoso.test");
    const [ev] = (await graph(fake, "GET", "/me/events", { token })).body.value;
    expect((await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, { token, body: { recurrence } })).status).toBe(501);
  });
});
