/**
 * Recurring events on the Google Calendar fake, as Google stores them:
 *
 * - A series is one stored event (the master) carrying `recurrence` (one
 *   `RRULE` line, any `EXDATE` lines), expanded in its `start.timeZone`
 *   (all-day: the calendar's zone) by the shared engine.
 * - An instance has the id `<masterId>_<YYYYMMDDTHHMMSSZ>` (its original
 *   start in UTC), or `<masterId>_<YYYYMMDD>` for an all-day series, plus
 *   `recurringEventId` and `originalStartTime`. Untouched instances are
 *   never stored: they are computed from the master on every read.
 * - A changed or cancelled instance (an exception) is stored under its
 *   instance id and replaces the computed one; a cancelled one is a
 *   `cancelled` tombstone, as a deleted event is.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import {
  addDays,
  expand,
  isBounded,
  occurrenceAt,
  parseExDate,
  parseRRule,
  RecurrenceSyntaxError,
  RecurrenceUnsupportedError,
  type Moment,
  type Occurrence,
  type Series,
} from "../../shared/recurrence.ts";
import { wallTime } from "../../shared/zone.ts";
import type { CalendarRecord, StoredEvent, StoredTime } from "./data.ts";

const pad = (n: number, w = 2): string => String(n).padStart(w, "0");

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

/** A series master: an event with recurrence that isn't itself an instance. */
export function isMaster(e: StoredEvent): boolean {
  return e.recurrence !== undefined && e.recurringEventId === undefined;
}

/**
 * True when a write changes where a series' instances fall: the start
 * (instant, all-day date or zone) or the recurrence lines. The end only
 * changes their length, which stored instances keep as they are.
 */
export function seriesShapeChanged(existing: Pick<StoredEvent, "start" | "recurrence">, next: Pick<StoredEvent, "start" | "recurrence">): boolean {
  return (
    existing.start.ms !== next.start.ms ||
    existing.start.date !== next.start.date ||
    existing.start.timeZone !== next.start.timeZone ||
    JSON.stringify(existing.recurrence ?? null) !== JSON.stringify(next.recurrence ?? null)
  );
}

/** The zone a master's instances repeat in. */
export function seriesZone(master: Pick<StoredEvent, "start">, calendarTz: string): string {
  return master.start.date !== undefined ? calendarTz : (master.start.timeZone ?? calendarTz);
}

/**
 * The series a master's fields describe. Throws `RecurrenceSyntaxError` for
 * a line that doesn't parse and `RecurrenceUnsupportedError` for one the
 * fake doesn't model (`RDATE`, `EXRULE`, a second `RRULE`, an unmodelled
 * rule part).
 */
export function seriesOf(master: Pick<StoredEvent, "start" | "end" | "recurrence">, calendarTz: string): Series {
  const zone = seriesZone(master, calendarTz);
  const rules = [];
  const exclude: Moment[] = [];
  for (const line of master.recurrence ?? []) {
    const name = /^([A-Z-]+)[;:]/i.exec(line.trim())?.[1]?.toUpperCase();
    if (name === "RRULE") rules.push(parseRRule(line));
    else if (name === "EXDATE") exclude.push(...parseExDate(line, zone));
    else if (name === "RDATE" || name === "EXRULE") throw new RecurrenceUnsupportedError(`${name} lines`);
    else throw new RecurrenceSyntaxError(`not a recurrence line: ${line}`);
  }
  if (rules.length !== 1) throw new RecurrenceUnsupportedError(rules.length === 0 ? "a recurrence without an RRULE" : "more than one RRULE");
  const allDay = master.start.date !== undefined;
  const start = wallTime(master.start.ms, zone);
  return {
    start: allDay ? { ...start, h: 0, mi: 0, s: 0 } : start,
    timeZone: zone,
    allDay,
    durationMs: master.end.ms - master.start.ms,
    rule: rules[0]!,
    exclude,
  };
}

/** The instance id of `occ`: `<master>_<UTC basic start>`, or `<master>_<YYYYMMDD>` all-day. */
export function instanceId(masterId: string, occ: Occurrence, allDay: boolean): string {
  if (allDay) return `${masterId}_${occ.date.replaceAll("-", "")}`;
  const d = new Date(occ.startMs);
  const stamp = `${pad(d.getUTCFullYear(), 4)}${pad(d.getUTCMonth() + 1)}${pad(d.getUTCDate())}T${pad(d.getUTCHours())}${pad(d.getUTCMinutes())}${pad(d.getUTCSeconds())}Z`;
  return `${masterId}_${stamp}`;
}

/** The master id and original start an instance id names, or null when it isn't one. */
export function parseInstanceId(id: string): { masterId: string; at: Moment } | null {
  const m = /^(.+)_(\d{4})(\d{2})(\d{2})(?:T(\d{2})(\d{2})(\d{2})Z)?$/.exec(id);
  if (!m) return null;
  const [, masterId, y, mo, d, h, mi, s] = m;
  if (h === undefined) return { masterId: masterId!, at: { kind: "date", date: `${y}-${mo}-${d}` } };
  const ms = Date.UTC(+y!, +mo! - 1, +d!, +h, +mi!, +s!);
  return Number.isNaN(ms) ? null : { masterId: masterId!, at: { kind: "instant", ms } };
}

function timeOf(master: StoredEvent, ms: number, date: string | undefined): StoredTime {
  if (date !== undefined) return { ms, date };
  return master.start.timeZone !== undefined ? { ms, timeZone: master.start.timeZone } : { ms };
}

/** The computed (unstored) instance of `master` at `occ`. */
export function instanceOf(master: StoredEvent, occ: Occurrence): StoredEvent {
  const { recurrence: _r, ...rest } = master;
  const allDay = master.start.date !== undefined;
  const days = allDay ? Math.max(1, Math.round((master.end.ms - master.start.ms) / 86_400_000)) : 0;
  const start = timeOf(master, occ.startMs, allDay ? occ.date : undefined);
  return {
    ...JSON.parse(JSON.stringify(rest)),
    id: instanceId(master.id, occ, allDay),
    recurringEventId: master.id,
    originalStart: { ...start },
    start,
    end: timeOf(master, occ.endMs, allDay ? addDays(occ.date, days) : undefined),
  };
}

/**
 * Every single event of `events` overlapping `[fromMs, toMs)`: one-off events
 * and stored instances as they are (any status, any time: the caller
 * filters), and each live master's computed instances in the window, less
 * the ones stored as exceptions. Masters themselves are left out.
 */
export function singleEvents(events: StoredEvent[], calendar: CalendarRecord, fromMs: number, toMs: number): StoredEvent[] {
  const stored = new Set(events.map((e) => e.id));
  const out: StoredEvent[] = [];
  for (const e of events) {
    if (!isMaster(e)) {
      out.push(e);
      continue;
    }
    if (e.status === "cancelled") continue;
    const occurrences = modelled(() => expand(seriesOf(e, calendar.timeZone), fromMs, toMs));
    for (const occ of occurrences) {
      const instance = instanceOf(e, occ);
      if (!stored.has(instance.id)) out.push(instance);
    }
  }
  return out;
}

/** True when a live master has an instance overlapping the window (open ends allowed). */
export function seriesOverlaps(master: StoredEvent, calendar: CalendarRecord, fromMs: number | null, toMs: number | null): boolean {
  const series = modelled(() => seriesOf(master, calendar.timeZone));
  if (toMs === null && !isBounded(series)) return true;
  // One occurrence answers the question, however long the series runs.
  return modelled(() => expand(series, fromMs ?? -Infinity, toMs ?? Infinity, 1)).length > 0;
}

/**
 * The event `id` names on the calendar: a stored one, else the computed
 * instance of a stored master (cancelled when the master is), else
 * undefined.
 */
export function resolveEvent(events: (id: string) => StoredEvent | undefined, calendar: CalendarRecord, id: string): StoredEvent | undefined {
  const stored = events(id);
  if (stored) return stored;
  const parsed = parseInstanceId(id);
  const master = parsed && events(parsed.masterId);
  if (!parsed || !master || !isMaster(master)) return undefined;
  const occ = modelled(() => occurrenceAt(seriesOf(master, calendar.timeZone), parsed.at));
  const instance = occ && instanceOf(master, occ);
  // Only the id the instance really has: a date form on a timed series (or the reverse) names nothing.
  return instance && instance.id === id ? instance : undefined;
}
