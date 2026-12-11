import { describe, expect, it } from "vitest";
import {
  expand,
  isBounded,
  occurrenceAt,
  parseExDate,
  parseRRule,
  RecurrenceSyntaxError,
  RecurrenceUnsupportedError,
  type Series,
} from "../../src/shared/recurrence.ts";

const H = 3_600_000;
const DAY = 24 * H;

function series(over: Partial<Series> & Pick<Series, "rule">): Series {
  return {
    start: { y: 2026, mo: 1, d: 5, h: 9, mi: 0, s: 0 }, // Monday
    timeZone: "UTC",
    allDay: false,
    durationMs: H,
    exclude: [],
    ...over,
  };
}

const starts = (s: Series, from: number, to: number) => expand(s, from, to).map((o) => new Date(o.startMs).toISOString());

describe("RRULE parsing", () => {
  it("reads FREQ, INTERVAL, BYDAY, COUNT, UNTIL and WKST", () => {
    expect(parseRRule("RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,WE;COUNT=6;WKST=SU")).toEqual({
      freq: "WEEKLY",
      interval: 2,
      byDay: [0, 2],
      count: 6,
      until: null,
      weekStart: 6,
    });
    expect(parseRRule("RRULE:FREQ=DAILY;UNTIL=20260110T235959Z").until).toEqual({ kind: "instant", ms: Date.UTC(2026, 0, 10, 23, 59, 59) });
    expect(parseRRule("RRULE:FREQ=DAILY;UNTIL=20260110").until).toEqual({ kind: "date", date: "2026-01-10" });
    expect(parseRRule("RRULE:FREQ=DAILY")).toMatchObject({ interval: 1, byDay: null, count: null, until: null, weekStart: 0 });
  });

  it("refuses a malformed rule as a syntax error", () => {
    for (const bad of ["FREQ=DAILY", "RRULE:", "RRULE:FREQ=DAILY;INTERVAL=0", "RRULE:FREQ=DAILY;COUNT=x", "RRULE:FREQ=DAILY;COUNT=2;UNTIL=20260110", "RRULE:FREQ=WEEKLY;BYDAY=XX", "RRULE:INTERVAL=2"]) {
      expect(() => parseRRule(bad), bad).toThrow(RecurrenceSyntaxError);
    }
  });

  it("refuses a valid rule it doesn't model as unsupported", () => {
    for (const rule of ["RRULE:FREQ=MONTHLY", "RRULE:FREQ=YEARLY", "RRULE:FREQ=WEEKLY;BYDAY=1MO", "RRULE:FREQ=WEEKLY;BYSETPOS=1", "RRULE:FREQ=DAILY;BYDAY=MO", "RRULE:FREQ=DAILY;BYHOUR=9"]) {
      expect(() => parseRRule(rule), rule).toThrow(RecurrenceUnsupportedError);
    }
  });

  it("reads EXDATE in UTC, TZID and date forms", () => {
    expect(parseExDate("EXDATE:20260107T090000Z,20260108T090000Z", "UTC")).toEqual([
      { kind: "instant", ms: Date.UTC(2026, 0, 7, 9) },
      { kind: "instant", ms: Date.UTC(2026, 0, 8, 9) },
    ]);
    expect(parseExDate("EXDATE;TZID=Australia/Sydney:20260107T200000", "UTC")).toEqual([{ kind: "instant", ms: Date.UTC(2026, 0, 7, 9) }]);
    expect(parseExDate("EXDATE;VALUE=DATE:20260107", "UTC")).toEqual([{ kind: "date", date: "2026-01-07" }]);
    expect(() => parseExDate("EXDATE;TZID=Mars/Olympus:20260107T200000", "UTC")).toThrow(RecurrenceSyntaxError);
    expect(() => parseExDate("EXDATE:2026-01-07", "UTC")).toThrow(RecurrenceSyntaxError);
  });
});

describe("expansion", () => {
  it("expands a daily rule inside the window only (overlap, not containment)", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=DAILY") });
    expect(starts(s, Date.UTC(2026, 0, 6, 9, 30), Date.UTC(2026, 0, 8, 9))).toEqual(["2026-01-06T09:00:00.000Z", "2026-01-07T09:00:00.000Z"]);
  });

  it("steps INTERVAL days and stops at COUNT, counting from the first occurrence", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=DAILY;INTERVAL=3;COUNT=3") });
    expect(starts(s, 0, Date.UTC(2027, 0, 1))).toEqual(["2026-01-05T09:00:00.000Z", "2026-01-08T09:00:00.000Z", "2026-01-11T09:00:00.000Z"]);
    expect(starts(s, Date.UTC(2026, 0, 9), Date.UTC(2027, 0, 1))).toEqual(["2026-01-11T09:00:00.000Z"]);
  });

  it("stops at UNTIL inclusively, as an instant or a local date", () => {
    const at = series({ rule: parseRRule("RRULE:FREQ=DAILY;UNTIL=20260107T090000Z") });
    expect(starts(at, 0, Date.UTC(2027, 0, 1))).toHaveLength(3);
    const date = series({ rule: parseRRule("RRULE:FREQ=DAILY;UNTIL=20260107"), timeZone: "Australia/Sydney", start: { y: 2026, mo: 1, d: 5, h: 22, mi: 0, s: 0 } });
    expect(expand(date, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-06", "2026-01-07"]);
  });

  it("expands weekly BYDAY within each week, INTERVAL weeks apart from the week start", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,WE,FR;COUNT=5") });
    expect(expand(s, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-07", "2026-01-09", "2026-01-19", "2026-01-21"]);
    // No BYDAY: the first occurrence's weekday.
    const plain = series({ rule: parseRRule("RRULE:FREQ=WEEKLY;COUNT=2") });
    expect(expand(plain, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-12"]);
  });

  it("puts weeks on WKST: with INTERVAL=2 a Sunday start of week changes which Sundays count", () => {
    // DTSTART Monday 5 Jan, BYDAY=MO,SU. WKST=MO: weeks Mon-Sun, so Sun 11 Jan is in week 1.
    const mo = series({ rule: parseRRule("RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,SU;COUNT=4;WKST=MO") });
    expect(expand(mo, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-11", "2026-01-19", "2026-01-25"]);
    // WKST=SU: weeks Sun-Sat, Sun 4 Jan starts week 1 (before DTSTART, skipped); Sun 18 Jan starts week 3.
    const su = series({ rule: parseRRule("RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,SU;COUNT=4;WKST=SU") });
    expect(expand(su, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-18", "2026-01-19", "2026-02-01"]);
  });

  it("keeps the wall-clock time across DST in the series' zone", () => {
    // New York: DST starts Sun 8 Mar 2026. 09:00 local is 14:00Z before, 13:00Z after.
    const s = series({ timeZone: "America/New_York", start: { y: 2026, mo: 3, d: 6, h: 9, mi: 0, s: 0 }, rule: parseRRule("RRULE:FREQ=DAILY;COUNT=4") });
    expect(starts(s, 0, Date.UTC(2027, 0, 1))).toEqual([
      "2026-03-06T14:00:00.000Z",
      "2026-03-07T14:00:00.000Z",
      "2026-03-08T13:00:00.000Z",
      "2026-03-09T13:00:00.000Z",
    ]);
    // Sydney: DST ends Sun 5 Apr 2026. 09:00 local is 22:00Z the day before, then 23:00Z.
    const syd = series({ timeZone: "Australia/Sydney", start: { y: 2026, mo: 4, d: 4, h: 9, mi: 0, s: 0 }, rule: parseRRule("RRULE:FREQ=DAILY;COUNT=2") });
    expect(starts(syd, 0, Date.UTC(2027, 0, 1))).toEqual(["2026-04-03T22:00:00.000Z", "2026-04-04T23:00:00.000Z"]);
  });

  it("removes excluded occurrences after COUNT is applied", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=DAILY;COUNT=3"), exclude: [{ kind: "instant", ms: Date.UTC(2026, 0, 6, 9) }] });
    expect(expand(s, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-07"]);
    const byDate = series({ rule: parseRRule("RRULE:FREQ=DAILY;COUNT=3"), exclude: [{ kind: "date", date: "2026-01-07" }] });
    expect(expand(byDate, 0, Date.UTC(2027, 0, 1)).map((o) => o.date)).toEqual(["2026-01-05", "2026-01-06"]);
  });

  it("expands all-day series as local dates, a day long in the zone", () => {
    const s = series({ allDay: true, timeZone: "America/New_York", start: { y: 2026, mo: 3, d: 7, h: 0, mi: 0, s: 0 }, durationMs: DAY, rule: parseRRule("RRULE:FREQ=DAILY;COUNT=2") });
    const occ = expand(s, 0, Date.UTC(2027, 0, 1));
    expect(occ.map((o) => o.date)).toEqual(["2026-03-07", "2026-03-08"]);
    // 8 March is 23 hours long in New York.
    expect(occ[1]!.endMs - occ[1]!.startMs).toBe(23 * H);
  });

  it("refuses a first occurrence that isn't an occurrence of its rule", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=WEEKLY;BYDAY=TU") });
    expect(() => expand(s, 0, Date.UTC(2027, 0, 1))).toThrow(RecurrenceUnsupportedError);
  });

  it("knows whether a series ends, and refuses to expand an endless one without an end", () => {
    expect(isBounded(series({ rule: parseRRule("RRULE:FREQ=DAILY;COUNT=2") }))).toBe(true);
    expect(isBounded(series({ rule: parseRRule("RRULE:FREQ=DAILY;UNTIL=20260110") }))).toBe(true);
    const endless = series({ rule: parseRRule("RRULE:FREQ=DAILY") });
    expect(isBounded(endless)).toBe(false);
    expect(() => expand(endless, 0, Infinity)).toThrow(RecurrenceUnsupportedError);
    expect(expand(series({ rule: parseRRule("RRULE:FREQ=DAILY;COUNT=2") }), 0, Infinity)).toHaveLength(2);
  });

  it("finds the occurrence that starts at an instant or on a date, unless excluded", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=DAILY;COUNT=3"), exclude: [{ kind: "instant", ms: Date.UTC(2026, 0, 6, 9) }] });
    expect(occurrenceAt(s, { kind: "instant", ms: Date.UTC(2026, 0, 7, 9) })).toMatchObject({ date: "2026-01-07" });
    expect(occurrenceAt(s, { kind: "date", date: "2026-01-07" })).toMatchObject({ startMs: Date.UTC(2026, 0, 7, 9) });
    expect(occurrenceAt(s, { kind: "instant", ms: Date.UTC(2026, 0, 6, 9) })).toBeUndefined();
    expect(occurrenceAt(s, { kind: "instant", ms: Date.UTC(2026, 0, 7, 10) })).toBeUndefined();
    expect(occurrenceAt(s, { kind: "date", date: "2026-01-08" })).toBeUndefined();
  });
});

describe("expansion with a limit", () => {
  it("stops after `limit` occurrences, however far the series runs", () => {
    const s = series({ rule: parseRRule("RRULE:FREQ=DAILY;UNTIL=29991231") });
    expect(expand(s, Date.UTC(2026, 0, 7), Infinity, 1).map((o) => o.date)).toEqual(["2026-01-07"]);
    expect(expand(s, 0, Infinity, 2)).toHaveLength(2);
  });
});
