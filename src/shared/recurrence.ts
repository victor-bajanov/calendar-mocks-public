/**
 * Recurrence expansion, shared by both providers: Google's RFC 5545 lines
 * (`RRULE`, `EXDATE`) and Graph's `patternedRecurrence` both map onto one
 * `Series`, expanded in the series' own zone so a 09:00 meeting stays at
 * 09:00 local across a DST change.
 *
 * Modelled: `FREQ=DAILY` and `FREQ=WEEKLY`, `INTERVAL`, weekly `BYDAY`
 * (plain weekdays) and `WKST`, `COUNT` or `UNTIL` (an instant, or a date
 * read in the series' zone), and excluded occurrences. Anything else RFC
 * 5545 allows is `RecurrenceUnsupportedError` (the modules answer it with a
 * 501); text that isn't a rule at all is `RecurrenceSyntaxError` (a 400).
 * A first occurrence that isn't an occurrence of its own rule (RFC 5545
 * leaves that set undefined) is unsupported too.
 */

import { isTimeZone, localToInstant, validFields, type LocalTime } from "./zone.ts";

/** A malformed rule or date: the provider's 400. */
export class RecurrenceSyntaxError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "RecurrenceSyntaxError";
  }
}

/** A valid rule the fake doesn't model: a 501. */
export class RecurrenceUnsupportedError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "RecurrenceUnsupportedError";
  }
}

/** A point a rule ends at or an exclusion names: an instant, or a local date (`YYYY-MM-DD`). */
export type Moment = { kind: "instant"; ms: number } | { kind: "date"; date: string };

/** Weekdays as numbers, Monday 0 to Sunday 6. */
export const WEEKDAYS = ["MO", "TU", "WE", "TH", "FR", "SA", "SU"] as const;

export interface Rule {
  freq: "DAILY" | "WEEKLY";
  interval: number;
  /** Weekly only: the weekdays (0 = Monday), or null for the first occurrence's. */
  byDay: number[] | null;
  count: number | null;
  until: Moment | null;
  /** The first day of the week (0 = Monday), which `INTERVAL` weeks step from. */
  weekStart: number;
}

export interface Series {
  /** Wall-clock start of the first occurrence, in `timeZone`. */
  start: LocalTime;
  timeZone: string;
  /** All-day: occurrences are whole local days; `durationMs` is read as whole days. */
  allDay: boolean;
  durationMs: number;
  rule: Rule;
  /** Occurrences removed from the set (after `COUNT` is applied, as RFC 5545 says). */
  exclude: Moment[];
}

export interface Occurrence {
  startMs: number;
  endMs: number;
  /** The occurrence's local date in the series' zone, `YYYY-MM-DD`. */
  date: string;
}

const DAY_MS = 86_400_000;
/** Candidates one expansion may walk before giving up (a 501, not a hang). */
const MAX_CANDIDATES = 200_000;
const FREQS = ["SECONDLY", "MINUTELY", "HOURLY", "DAILY", "WEEKLY", "MONTHLY", "YEARLY"];
const UNMODELLED_PARTS = ["BYSECOND", "BYMINUTE", "BYHOUR", "BYMONTHDAY", "BYYEARDAY", "BYWEEKNO", "BYMONTH", "BYSETPOS", "RSCALE", "SKIP"];

const pad = (n: number, w = 2): string => String(n).padStart(w, "0");

function weekday(text: string): number {
  const at = (WEEKDAYS as readonly string[]).indexOf(text);
  if (at < 0) throw new RecurrenceSyntaxError(`not a weekday: ${text}`);
  return at;
}

function positive(text: string, part: string): number {
  if (!/^\d+$/.test(text) || Number(text) < 1) throw new RecurrenceSyntaxError(`${part} must be a positive integer`);
  return Number(text);
}

/** `YYYYMMDD` to `YYYY-MM-DD`, or null when it isn't a real date. */
function basicDate(text: string): string | null {
  const m = /^(\d{4})(\d{2})(\d{2})$/.exec(text);
  if (!m) return null;
  const t = { y: +m[1]!, mo: +m[2]!, d: +m[3]!, h: 0, mi: 0, s: 0 };
  return validFields(t) ? `${m[1]}-${m[2]}-${m[3]}` : null;
}

/** `YYYYMMDDTHHMMSS` to wall-clock fields, or null. */
function basicLocal(text: string): LocalTime | null {
  const m = /^(\d{4})(\d{2})(\d{2})T(\d{2})(\d{2})(\d{2})$/.exec(text);
  if (!m) return null;
  const t = { y: +m[1]!, mo: +m[2]!, d: +m[3]!, h: +m[4]!, mi: +m[5]!, s: +m[6]! };
  return validFields(t) ? t : null;
}

/** One `RRULE:` line. */
export function parseRRule(line: string): Rule {
  const m = /^RRULE:(.+)$/i.exec(line.trim());
  if (!m) throw new RecurrenceSyntaxError("a rule starts with RRULE:");
  const parts = new Map<string, string>();
  for (const part of m[1]!.split(";")) {
    const eq = part.indexOf("=");
    if (eq <= 0) throw new RecurrenceSyntaxError(`malformed rule part ${JSON.stringify(part)}`);
    const key = part.slice(0, eq).toUpperCase();
    if (parts.has(key)) throw new RecurrenceSyntaxError(`${key} given twice`);
    parts.set(key, part.slice(eq + 1));
  }
  for (const key of parts.keys()) {
    if (UNMODELLED_PARTS.includes(key)) throw new RecurrenceUnsupportedError(`${key} in a rule`);
    if (!["FREQ", "INTERVAL", "COUNT", "UNTIL", "BYDAY", "WKST"].includes(key)) throw new RecurrenceSyntaxError(`unknown rule part ${key}`);
  }
  const freq = parts.get("FREQ")?.toUpperCase();
  if (freq === undefined) throw new RecurrenceSyntaxError("a rule needs FREQ");
  if (!FREQS.includes(freq)) throw new RecurrenceSyntaxError(`unknown FREQ ${freq}`);
  if (freq !== "DAILY" && freq !== "WEEKLY") throw new RecurrenceUnsupportedError(`FREQ=${freq}`);
  const interval = parts.has("INTERVAL") ? positive(parts.get("INTERVAL")!, "INTERVAL") : 1;
  const count = parts.has("COUNT") ? positive(parts.get("COUNT")!, "COUNT") : null;
  let until: Moment | null = null;
  if (parts.has("UNTIL")) {
    if (count !== null) throw new RecurrenceSyntaxError("COUNT and UNTIL can't both be given");
    const text = parts.get("UNTIL")!.toUpperCase();
    const date = basicDate(text);
    const local = text.endsWith("Z") ? basicLocal(text.slice(0, -1)) : null;
    if (date !== null) until = { kind: "date", date };
    else if (local !== null) until = { kind: "instant", ms: localToInstant(local, "UTC") };
    else if (basicLocal(text) !== null) throw new RecurrenceUnsupportedError("a floating UNTIL (a date-time without Z)");
    else throw new RecurrenceSyntaxError(`malformed UNTIL ${text}`);
  }
  let byDay: number[] | null = null;
  if (parts.has("BYDAY")) {
    byDay = [];
    for (const d of parts.get("BYDAY")!.toUpperCase().split(",")) {
      const dm = /^([+-]?\d{1,2})?([A-Z]{2})$/.exec(d);
      if (!dm) throw new RecurrenceSyntaxError(`malformed BYDAY ${d}`);
      const day = weekday(dm[2]!);
      if (dm[1] !== undefined) throw new RecurrenceUnsupportedError(`BYDAY with an ordinal (${d})`);
      if (!byDay.includes(day)) byDay.push(day);
    }
    if (freq === "DAILY") throw new RecurrenceUnsupportedError("BYDAY with FREQ=DAILY");
  }
  const weekStart = parts.has("WKST") ? weekday(parts.get("WKST")!.toUpperCase()) : 0;
  return { freq, interval, byDay, count, until, weekStart };
}

/**
 * One `EXDATE` line: `EXDATE:20260107T090000Z`, `EXDATE;TZID=Zone:20260107T090000`,
 * `EXDATE;VALUE=DATE:20260107`, comma-separated lists of each. A floating
 * date-time is read in `seriesZone`.
 */
export function parseExDate(line: string, seriesZone: string): Moment[] {
  const m = /^EXDATE((?:;[^:;]+)*):(.+)$/i.exec(line.trim());
  if (!m) throw new RecurrenceSyntaxError("malformed EXDATE");
  let zone = seriesZone;
  let dates = false;
  for (const param of m[1]!.split(";").filter((p) => p !== "")) {
    const [key, value] = param.split("=") as [string, string | undefined];
    if (key.toUpperCase() === "TZID" && value !== undefined && isTimeZone(value)) zone = value;
    else if (key.toUpperCase() === "VALUE" && value?.toUpperCase() === "DATE") dates = true;
    else if (!(key.toUpperCase() === "VALUE" && value?.toUpperCase() === "DATE-TIME")) throw new RecurrenceSyntaxError(`malformed EXDATE parameter ${param}`);
  }
  return m[2]!.split(",").map((raw): Moment => {
    const text = raw.trim().toUpperCase();
    const date = basicDate(text);
    if (date !== null) return { kind: "date", date };
    if (dates) throw new RecurrenceSyntaxError(`malformed EXDATE date ${text}`);
    const utc = text.endsWith("Z") ? basicLocal(text.slice(0, -1)) : null;
    if (utc !== null) return { kind: "instant", ms: localToInstant(utc, "UTC") };
    const local = basicLocal(text);
    if (local === null) throw new RecurrenceSyntaxError(`malformed EXDATE value ${text}`);
    return { kind: "instant", ms: localToInstant(local, zone) };
  });
}

/** True when the series ends (`COUNT` or `UNTIL`). */
export function isBounded(series: Series): boolean {
  return series.rule.count !== null || series.rule.until !== null;
}

const dayNumber = (t: Pick<LocalTime, "y" | "mo" | "d">): number => Date.UTC(t.y, t.mo - 1, t.d) / DAY_MS;
/** Monday 0 to Sunday 6. */
const weekdayOf = (day: number): number => (new Date(day * DAY_MS).getUTCDay() + 6) % 7;

function fieldsOfDay(day: number): Pick<LocalTime, "y" | "mo" | "d"> {
  const d = new Date(day * DAY_MS);
  return { y: d.getUTCFullYear(), mo: d.getUTCMonth() + 1, d: d.getUTCDate() };
}

const isoDate = (day: number): string => {
  const f = fieldsOfDay(day);
  return `${pad(f.y, 4)}-${pad(f.mo)}-${pad(f.d)}`;
};

/** The rule's candidate days (day numbers), in order, from the first occurrence's. */
function* candidateDays(series: Series): Generator<number> {
  const { rule } = series;
  const first = dayNumber(series.start);
  if (rule.freq === "DAILY") {
    for (let k = 0; ; k++) yield first + k * rule.interval;
  }
  const days = rule.byDay ?? [weekdayOf(first)];
  if (!days.includes(weekdayOf(first))) {
    throw new RecurrenceUnsupportedError("a first occurrence on a weekday its rule doesn't list (RFC 5545 leaves that set undefined)");
  }
  const weekStartDay = first - ((weekdayOf(first) - rule.weekStart + 7) % 7);
  const offsets = days.map((d) => (d - rule.weekStart + 7) % 7).sort((a, b) => a - b);
  for (let k = 0; ; k++) {
    for (const off of offsets) {
      const day = weekStartDay + k * 7 * rule.interval + off;
      if (day >= first) yield day;
    }
  }
}

function occurrenceOn(series: Series, day: number): Occurrence {
  const f = fieldsOfDay(day);
  if (series.allDay) {
    const days = Math.max(1, Math.round(series.durationMs / DAY_MS));
    const startMs = localToInstant({ ...f, h: 0, mi: 0, s: 0 }, series.timeZone);
    const endMs = localToInstant({ ...fieldsOfDay(day + days), h: 0, mi: 0, s: 0 }, series.timeZone);
    return { startMs, endMs, date: isoDate(day) };
  }
  const startMs = localToInstant({ ...f, h: series.start.h, mi: series.start.mi, s: series.start.s }, series.timeZone);
  return { startMs, endMs: startMs + series.durationMs, date: isoDate(day) };
}

function excluded(series: Series, o: Occurrence): boolean {
  return series.exclude.some((x) => (x.kind === "instant" ? x.ms === o.startMs : x.date === o.date));
}

/**
 * The occurrences overlapping `[fromMs, toMs)` (a zero-length one when it
 * starts inside), in start order, at most `limit` of them. An endless
 * series needs a finite `toMs`.
 */
export function expand(series: Series, fromMs: number, toMs: number, limit = Infinity): Occurrence[] {
  if (!Number.isFinite(toMs) && !isBounded(series)) throw new RecurrenceUnsupportedError("expanding an endless series without an end to the window");
  const { count, until } = series.rule;
  const out: Occurrence[] = [];
  let n = 0;
  for (const day of candidateDays(series)) {
    if (++n > MAX_CANDIDATES) throw new RecurrenceUnsupportedError(`a series of more than ${MAX_CANDIDATES} occurrences`);
    if (count !== null && n > count) break;
    const o = occurrenceOn(series, day);
    if (until !== null && (until.kind === "instant" ? o.startMs > until.ms : o.date > until.date)) break;
    if (o.startMs >= toMs) break;
    if (excluded(series, o)) continue;
    const overlaps = o.endMs === o.startMs ? o.startMs >= fromMs : o.endMs > fromMs;
    if (overlaps) out.push(o);
    if (out.length >= limit) break;
  }
  return out;
}

/** The (not excluded) occurrence starting at the instant, or on the local date. */
export function occurrenceAt(series: Series, at: Moment): Occurrence | undefined {
  if (at.kind === "instant") return expand(series, at.ms, at.ms + 1).find((o) => o.startMs === at.ms);
  const [y, mo, d] = at.date.split("-").map(Number) as [number, number, number];
  const day = dayNumber({ y, mo, d });
  const from = localToInstant({ ...fieldsOfDay(day - 1), h: 0, mi: 0, s: 0 }, series.timeZone);
  const to = localToInstant({ ...fieldsOfDay(day + 2), h: 0, mi: 0, s: 0 }, series.timeZone);
  return expand(series, from, to).find((o) => o.date === at.date);
}

/** `YYYY-MM-DD` of a day number's neighbour, for callers stepping dates. */
export function addDays(date: string, days: number): string {
  const [y, mo, d] = date.split("-").map(Number) as [number, number, number];
  return isoDate(dayNumber({ y, mo, d }) + days);
}
