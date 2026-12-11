/**
 * Recurring events on the Graph fake, as Exchange shows them through Graph:
 *
 * - A series is one stored event, the `seriesMaster`, carrying a
 *   `patternedRecurrence` (`daily` or `weekly` patterns; `noEnd`, `endDate`
 *   or `numbered` ranges), expanded in the zone its `start` named (an IANA
 *   zone, or UTC) by the shared engine.
 * - `calendarView` and its delta show `occurrence`s, never the master. An
 *   occurrence has its own ids (the fake derives them from the master's and
 *   the occurrence's local date; Graph's are opaque), its own `iCalUId`
 *   (the master's with the occurrence's date in the bytes Exchange keeps it
 *   in), `uid` = the master's `iCalUId`, and `seriesMasterId`.
 * - An occurrence written to becomes a stored `exception` under the same
 *   ids; a deleted one is remembered on the master (Graph's
 *   `cancelledOccurrences`) and is gone from every read.
 */

import { assertKnownFields, FakeUnimplementedError } from "../../core/errors.ts";
import {
  expand,
  occurrenceAt,
  RecurrenceUnsupportedError,
  type Occurrence,
  type Rule,
  type Series,
} from "../../shared/recurrence.ts";
import { isTimeZone, wallTime } from "../../shared/zone.ts";
import type { StoredEvent } from "./event.ts";
import { GraphInputError, IMMUTABLE_ID_PREFIX, REST_ID_PREFIX } from "./wire.ts";

/** A master's recurrence, normalised. */
export interface GraphRecurrence {
  pattern: { type: "daily" | "weekly"; interval: number; daysOfWeek: string[]; firstDayOfWeek: string };
  range: { type: "noEnd" | "endDate" | "numbered"; startDate: string; endDate: string | null; numberOfOccurrences: number | null };
}

const DAY_NAMES = ["monday", "tuesday", "wednesday", "thursday", "friday", "saturday", "sunday"];
const UNMODELLED_PATTERNS = ["absoluteMonthly", "relativeMonthly", "absoluteYearly", "relativeYearly"];
const DATE = /^\d{4}-\d{2}-\d{2}$/;

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

const invalid = (message: string) => new GraphInputError("ErrorInvalidRequest", message);

/** The 501 for a recurrence the fake doesn't model. */
export function unsupported(what: string): FakeUnimplementedError {
  return new FakeUnimplementedError({ kind: "body_field", field: "recurrence", what: `recurrence: ${what}` });
}

/** Runs `fn`, turning the engine's "not modelled" into the fake's 501. */
export function modelled<T>(fn: () => T): T {
  try {
    return fn();
  } catch (err) {
    if (err instanceof RecurrenceUnsupportedError) throw unsupported(err.message);
    throw err;
  }
}

/**
 * A `recurrence` body: Graph's 400 when malformed, a 501 for what isn't
 * modelled. `zone` is the range's `recurrenceTimeZone`, if given (checked
 * against the event's own zone by `checkSeries`).
 */
export function parseRecurrence(v: unknown, where: string): { recurrence: GraphRecurrence; zone?: string } {
  if (!isObj(v)) throw invalid("Property 'recurrence' must be a patternedRecurrence.");
  assertKnownFields(v, ["pattern", "range"], `${where} recurrence`);
  const { pattern, range } = v;
  if (!isObj(pattern) || !isObj(range)) throw invalid("A recurrence needs a pattern and a range.");
  assertKnownFields(pattern, ["type", "interval", "daysOfWeek", "firstDayOfWeek", "dayOfMonth", "month", "index"], `${where} recurrence.pattern`);
  assertKnownFields(range, ["type", "startDate", "endDate", "numberOfOccurrences", "recurrenceTimeZone"], `${where} recurrence.range`);
  if (typeof pattern.type === "string" && UNMODELLED_PATTERNS.includes(pattern.type)) throw unsupported(`pattern type ${pattern.type}`);
  if (pattern.type !== "daily" && pattern.type !== "weekly") throw invalid("The recurrence pattern type is invalid.");
  if (!Number.isInteger(pattern.interval) || (pattern.interval as number) < 1) throw invalid("The recurrence pattern interval must be a positive integer.");
  // The fields of other pattern types, at their defaults, as Graph hands them back.
  if ((pattern.dayOfMonth ?? 0) !== 0 || (pattern.month ?? 0) !== 0 || (pattern.index ?? "first") !== "first") {
    throw unsupported("dayOfMonth, month or index on a daily or weekly pattern");
  }
  const days = pattern.daysOfWeek ?? [];
  if (!Array.isArray(days) || days.some((d) => typeof d !== "string" || !DAY_NAMES.includes(d.toLowerCase()))) throw invalid("daysOfWeek must be days of the week.");
  if (pattern.type === "weekly" && days.length === 0) throw invalid("A weekly recurrence pattern needs daysOfWeek.");
  if (pattern.type === "daily" && days.length > 0) throw unsupported("daysOfWeek on a daily pattern");
  const first = pattern.firstDayOfWeek ?? "sunday";
  if (typeof first !== "string" || !DAY_NAMES.includes(first.toLowerCase())) throw invalid("firstDayOfWeek must be a day of the week.");

  if (range.type !== "noEnd" && range.type !== "endDate" && range.type !== "numbered") throw invalid("The recurrence range type is invalid.");
  if (typeof range.startDate !== "string" || !DATE.test(range.startDate)) throw invalid("The recurrence range needs a startDate.");
  let endDate: string | null = null;
  let count: number | null = null;
  if (range.type === "endDate") {
    if (typeof range.endDate !== "string" || !DATE.test(range.endDate) || range.endDate < range.startDate) throw invalid("An endDate range needs an endDate on or after its startDate.");
    endDate = range.endDate;
  }
  if (range.type === "numbered") {
    if (!Number.isInteger(range.numberOfOccurrences) || (range.numberOfOccurrences as number) < 1) throw invalid("A numbered range needs numberOfOccurrences.");
    count = range.numberOfOccurrences as number;
  }
  const zone = range.recurrenceTimeZone;
  if (zone !== undefined && zone !== null && typeof zone !== "string") throw invalid("recurrenceTimeZone must be a string.");
  const recurrence: GraphRecurrence = {
    pattern: { type: pattern.type, interval: pattern.interval as number, daysOfWeek: (days as string[]).map((d) => d.toLowerCase()), firstDayOfWeek: first.toLowerCase() },
    range: { type: range.type, startDate: range.startDate, endDate, numberOfOccurrences: count },
  };
  return typeof zone === "string" && zone !== "" ? { recurrence, zone } : { recurrence };
}

/** The zone a stored event's start names (UTC when it named none). */
export const zoneOf = (ev: Pick<StoredEvent, "timeZone">): string => ev.timeZone ?? "UTC";

function ruleOf(r: GraphRecurrence): Rule {
  return {
    freq: r.pattern.type === "daily" ? "DAILY" : "WEEKLY",
    interval: r.pattern.interval,
    byDay: r.pattern.type === "weekly" ? r.pattern.daysOfWeek.map((d) => DAY_NAMES.indexOf(d)) : null,
    count: r.range.numberOfOccurrences,
    until: r.range.endDate === null ? null : { kind: "date", date: r.range.endDate },
    weekStart: DAY_NAMES.indexOf(r.pattern.firstDayOfWeek),
  };
}

/** The series a master describes. */
export function seriesOf(master: Pick<StoredEvent, "startMs" | "endMs" | "isAllDay" | "timeZone" | "recurrence" | "cancelledDates">): Series {
  const zone = zoneOf(master);
  const start = wallTime(master.startMs, zone);
  return {
    start: master.isAllDay ? { ...start, h: 0, mi: 0, s: 0 } : start,
    timeZone: zone,
    allDay: master.isAllDay,
    durationMs: master.endMs - master.startMs,
    rule: ruleOf(master.recurrence!),
    exclude: (master.cancelledDates ?? []).map((date) => ({ kind: "date" as const, date })),
  };
}

const pad = (n: number, w = 2): string => String(n).padStart(w, "0");

/**
 * Checks a master's recurrence against its start: the range starts on the
 * start's local date, in the event's own zone, and the start is an
 * occurrence of the pattern (Graph would move it to the first one; the fake
 * doesn't model that).
 */
export function checkSeries(master: Pick<StoredEvent, "startMs" | "endMs" | "isAllDay" | "timeZone" | "recurrence" | "cancelledDates">, zone: string | undefined): void {
  const r = master.recurrence!;
  const tz = zoneOf(master);
  if (zone !== undefined && zone !== tz && !(isUtc(zone) && isUtc(tz))) throw unsupported(`recurrenceTimeZone ${JSON.stringify(zone)} other than the event's start zone`);
  const local = wallTime(master.startMs, tz);
  const date = `${pad(local.y, 4)}-${pad(local.mo)}-${pad(local.d)}`;
  if (r.range.startDate !== date) throw unsupported(`a range startDate (${r.range.startDate}) other than the start's date (${date})`);
  // Deleted occurrences don't count: a series whose first one was deleted still starts there.
  if (modelled(() => expand({ ...seriesOf(master), exclude: [] }, master.startMs, master.startMs + 1)).length === 0) {
    throw unsupported("a start that isn't an occurrence of its pattern");
  }
}

export function isUtc(zone: string): boolean {
  return ["UTC", "ETC/UTC", "GMT", "ETC/GMT", "Z"].includes(zone.toUpperCase());
}

/** True for a time zone the fake models on writes: UTC, or an IANA zone. */
export function modelledZone(zone: string): boolean {
  return isUtc(zone) || (zone.includes("/") && isTimeZone(zone));
}

/** Graph's `patternedRecurrence` of a master. */
export function renderRecurrence(ev: Pick<StoredEvent, "recurrence" | "timeZone">): Record<string, unknown> | null {
  const r = ev.recurrence;
  if (!r) return null;
  return {
    pattern: { type: r.pattern.type, interval: r.pattern.interval, month: 0, dayOfMonth: 0, daysOfWeek: [...r.pattern.daysOfWeek], firstDayOfWeek: r.pattern.firstDayOfWeek, index: "first" },
    range: {
      type: r.range.type,
      startDate: r.range.startDate,
      endDate: r.range.endDate ?? "0001-01-01",
      recurrenceTimeZone: zoneOf(ev),
      numberOfOccurrences: r.range.numberOfOccurrences ?? 0,
    },
  };
}

/** Where Exchange keeps an occurrence's date in an iCalUId (Global Object Id bytes 16-19, as hex). */
const DATE_AT = 32;

/** The length an iCalUId needs for its instance-date bytes. */
export const UID_DATE_END = DATE_AT + 8;

/** True when an iCalUId is long enough to carry an occurrence's date (a Global Object Id is). */
export function carriesDate(uid: string): boolean {
  return uid.length >= UID_DATE_END;
}

/** A series master's iCalUId: its instance-date bytes zero. */
export function masterUid(uid: string): string {
  return uid.length >= DATE_AT + 8 ? `${uid.slice(0, DATE_AT)}00000000${uid.slice(DATE_AT + 8)}` : uid;
}

/** An occurrence's iCalUId: the master's with the occurrence's date (year, month, day). */
export function occurrenceUid(master: string, date: string): string {
  const [y, m, d] = date.split("-").map(Number) as [number, number, number];
  const hex = `${y.toString(16).padStart(4, "0")}${m.toString(16).padStart(2, "0")}${d.toString(16).padStart(2, "0")}`.toUpperCase();
  return master.length >= DATE_AT + 8 ? `${master.slice(0, DATE_AT)}${hex}${master.slice(DATE_AT + 8)}` : `${master}${hex}`;
}

/** The occurrence date an iCalUId carries, if any. */
export function uidDate(uid: string): string | null {
  const hex = uid.slice(DATE_AT, DATE_AT + 8);
  if (!/^[0-9A-F]{8}$/i.test(hex) || hex === "00000000") return null;
  const y = parseInt(hex.slice(0, 4), 16);
  const m = parseInt(hex.slice(4, 6), 16);
  const d = parseInt(hex.slice(6, 8), 16);
  if (m < 1 || m > 12 || d < 1 || d > 31) return null;
  return `${pad(y, 4)}-${pad(m)}-${pad(d)}`;
}

/** An occurrence's ids: the master's with the local date (`YYYYMMDD`) before the padding. */
export function occurrenceIds(master: Pick<StoredEvent, "immutableId" | "restId">, date: string): { immutableId: string; restId: string } {
  const stamp = date.replaceAll("-", "");
  return { immutableId: `${master.immutableId.replace(/=+$/, "")}${stamp}=`, restId: `${master.restId.replace(/=+$/, "")}${stamp}=` };
}

const OCCURRENCE_ID = new RegExp(`^((?:${IMMUTABLE_ID_PREFIX}|${REST_ID_PREFIX})[A-Za-z0-9_-]{140})(\\d{4})(\\d{2})(\\d{2})=$`);

/** The master id (same form) and local date an occurrence id names, or null. */
export function parseOccurrenceId(id: string): { masterId: string; date: string } | null {
  const m = OCCURRENCE_ID.exec(id);
  return m ? { masterId: `${m[1]}=`, date: `${m[2]}-${m[3]}-${m[4]}` } : null;
}

/** The (unstored) occurrence of `master` at `occ`. */
export function occurrenceOf(master: StoredEvent, occ: Occurrence): StoredEvent {
  const { recurrence: _r, cancelledDates: _c, ...rest } = master;
  return {
    ...(JSON.parse(JSON.stringify(rest)) as Omit<StoredEvent, "recurrence" | "cancelledDates">),
    ...occurrenceIds(master, occ.date),
    iCalUId: occurrenceUid(master.iCalUId, occ.date),
    seriesUid: master.iCalUId,
    type: "occurrence",
    seriesMasterId: master.immutableId,
    originalStartMs: occ.startMs,
    startMs: occ.startMs,
    endMs: occ.endMs,
    transactionId: null,
  };
}

/** The master's occurrences overlapping `[fromMs, toMs)`, before exceptions are applied. */
export function occurrences(master: StoredEvent, fromMs: number, toMs: number): StoredEvent[] {
  return modelled(() => expand(seriesOf(master), fromMs, toMs)).map((o) => occurrenceOf(master, o));
}

/** The master's occurrence on a local date, unless cancelled. */
export function occurrenceOn(master: StoredEvent, date: string): StoredEvent | undefined {
  const occ = modelled(() => occurrenceAt(seriesOf(master), { kind: "date", date }));
  return occ && occurrenceOf(master, occ);
}
