/**
 * Wall-clock time in IANA zones, on `Intl` only (runtime-neutral): the
 * fields of an instant in a zone, a zone's offset, and the instant a wall
 * time names. Shared by both providers' calendars (Google event times,
 * recurrence expansion on either provider).
 */

export interface LocalTime {
  y: number;
  mo: number;
  d: number;
  h: number;
  mi: number;
  s: number;
}

/** True when the fields name a real date and time of day. */
export function validFields(t: LocalTime): boolean {
  if (t.mo < 1 || t.mo > 12 || t.d < 1 || t.h > 23 || t.mi > 59 || t.s > 59) return false;
  const days = new Date(Date.UTC(t.y, t.mo, 0)).getUTCDate();
  return t.d <= days;
}

/** The fields read as UTC, in epoch ms. */
export const utcOf = (t: LocalTime): number => Date.UTC(t.y, t.mo - 1, t.d, t.h, t.mi, t.s);

const formatters = new Map<string, Intl.DateTimeFormat>();

function formatter(timeZone: string): Intl.DateTimeFormat {
  let f = formatters.get(timeZone);
  if (!f) {
    f = new Intl.DateTimeFormat("en-US", {
      timeZone,
      hourCycle: "h23",
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
    });
    formatters.set(timeZone, f);
  }
  return f;
}

/** True for an IANA zone name `Intl` knows. */
export function isTimeZone(timeZone: string): boolean {
  if (timeZone === "") return false;
  try {
    formatter(timeZone);
    return true;
  } catch {
    return false;
  }
}

/** Wall-clock fields of `ms` in `timeZone`. */
export function wallTime(ms: number, timeZone: string): LocalTime {
  const parts: Record<string, number> = {};
  for (const p of formatter(timeZone).formatToParts(new Date(ms))) if (p.type !== "literal") parts[p.type] = Number(p.value);
  return { y: parts.year!, mo: parts.month!, d: parts.day!, h: parts.hour!, mi: parts.minute!, s: parts.second! };
}

/** The zone's offset from UTC at `ms`, in minutes. */
export function offsetMinutes(ms: number, timeZone: string): number {
  const whole = Math.floor(ms / 1000) * 1000;
  return Math.round((utcOf(wallTime(whole, timeZone)) - whole) / 60_000);
}

/**
 * The instant a wall time names in `timeZone`. A time skipped by a DST jump
 * moves forward by the jump; an ambiguous one takes the earlier instant.
 */
export function localToInstant(t: LocalTime, timeZone: string): number {
  const naive = utcOf(t);
  const before = offsetMinutes(naive - 86_400_000, timeZone);
  const after = offsetMinutes(naive + 86_400_000, timeZone);
  // Try both candidate offsets; prefer the one that round-trips (earlier first).
  const candidates = [...new Set([Math.max(before, after), Math.min(before, after)])].map((o) => naive - o * 60_000);
  for (const c of candidates) if (utcOf(wallTime(c, timeZone)) === naive) return c;
  // In a gap: shift by the jump, as Google does.
  return naive - Math.min(before, after) * 60_000;
}
