/**
 * Time handling for the Calendar fake, on `Intl` only (runtime-neutral):
 * RFC 3339 parsing as Google accepts it, IANA zone offsets, local wall time
 * to an instant, and Google's output form (`2026-01-07T20:00:00+11:00`,
 * `Z` for UTC calendars, whole seconds).
 */

import { isTimeZone, localToInstant, offsetMinutes, utcOf, validFields, wallTime, type LocalTime } from "../../shared/zone.ts";

export { isTimeZone, localToInstant, offsetMinutes, type LocalTime };

const INSTANT = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?(Z|[+-]\d{2}:\d{2})$/i;
const LOCAL = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.\d+)?$/;
const DATE = /^(\d{4})-(\d{2})-(\d{2})$/;
const UTC_ZONES = new Set(["UTC", "Etc/UTC", "GMT", "Etc/GMT", "Z"]);

function fieldsOf(m: RegExpExecArray): LocalTime {
  return { y: +m[1]!, mo: +m[2]!, d: +m[3]!, h: +m[4]!, mi: +m[5]!, s: +m[6]! };
}

/** An RFC 3339 timestamp with an offset, as epoch ms (whole seconds), or null. */
export function parseInstant(text: string): number | null {
  const m = INSTANT.exec(text);
  if (!m) return null;
  const t = fieldsOf(m);
  if (!validFields(t)) return null;
  const zone = m[7]!.toUpperCase();
  let offsetMin = 0;
  if (zone !== "Z") {
    const sign = zone.startsWith("-") ? -1 : 1;
    const [hh, mm] = zone.slice(1).split(":").map(Number) as [number, number];
    if (hh > 23 || mm > 59) return null;
    offsetMin = sign * (hh * 60 + mm);
  }
  return utcOf(t) - offsetMin * 60_000;
}

/** A wall-clock timestamp without an offset, or null. */
export function parseLocal(text: string): LocalTime | null {
  const m = LOCAL.exec(text);
  if (!m) return null;
  const t = fieldsOf(m);
  return validFields(t) ? t : null;
}

/** A `YYYY-MM-DD` date, or null. */
export function parseDate(text: string): LocalTime | null {
  const m = DATE.exec(text);
  if (!m) return null;
  const t: LocalTime = { y: +m[1]!, mo: +m[2]!, d: +m[3]!, h: 0, mi: 0, s: 0 };
  return validFields(t) ? t : null;
}

const pad = (n: number, w = 2): string => String(Math.abs(n)).padStart(w, "0");

/** Google's `dateTime` output: whole seconds, the zone's offset (`Z` for a UTC zone). */
export function formatDateTime(ms: number, timeZone: string): string {
  const t = wallTime(ms, timeZone);
  const base = `${pad(t.y, 4)}-${pad(t.mo)}-${pad(t.d)}T${pad(t.h)}:${pad(t.mi)}:${pad(t.s)}`;
  if (UTC_ZONES.has(timeZone)) return `${base}Z`;
  const off = offsetMinutes(ms, timeZone);
  return `${base}${off < 0 ? "-" : "+"}${pad(Math.trunc(off / 60))}:${pad(off % 60)}`;
}

/** `YYYY-MM-DD` of a date's fields. */
export function formatDate(t: LocalTime): string {
  return `${pad(t.y, 4)}-${pad(t.mo)}-${pad(t.d)}`;
}

/** RFC 3339 in UTC with milliseconds, as Google writes `created`, `updated`, `timeMin`. */
export function isoMs(ms: number): string {
  return new Date(ms).toISOString();
}
