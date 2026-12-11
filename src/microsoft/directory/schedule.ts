/**
 * `POST …/calendar/getSchedule`: the request body's parsing and one
 * schedule's `scheduleInformation`, as the signed-in user may see it.
 */

import { assertKnownFields, FakeUnimplementedError } from "../../core/errors.ts";
import type { StoredEvent } from "../graph-calendar/event.ts";
import { formatEventDateTime, GraphInputError, parseGraphDateTime } from "../graph-calendar/wire.ts";
import { seesPrivate, type Holding, type ScheduleLevel } from "./roles.ts";

/** Graph's limit on schedules per request. */
export const MAX_SCHEDULES = 20;
export const DEFAULT_INTERVAL_MIN = 30;

export interface ScheduleRequest {
  schedules: string[];
  startMs: number;
  endMs: number;
  intervalMin: number;
}

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

const invalid = (message: string) => new GraphInputError("ErrorInvalidParameter", message);

function parseTime(v: unknown, name: string): number {
  if (!isObj(v) || typeof v.dateTime !== "string" || typeof v.timeZone !== "string") {
    throw invalid(`${name} must be a dateTimeTimeZone {dateTime, timeZone}.`);
  }
  assertKnownFields(v, ["dateTime", "timeZone"], `getSchedule ${name}`);
  if (v.timeZone.toUpperCase() !== "UTC") {
    throw new FakeUnimplementedError({ kind: "behaviour", what: `getSchedule ${name}.timeZone ${JSON.stringify(v.timeZone)} (only UTC is modelled)` });
  }
  const ms = parseGraphDateTime(v.dateTime);
  if (Number.isNaN(ms)) throw invalid(`${name}.dateTime is not a valid date-time.`);
  return ms;
}

export function parseScheduleRequest(body: unknown): ScheduleRequest {
  if (!isObj(body)) throw invalid("The request body must be an object.");
  assertKnownFields(body, ["schedules", "startTime", "endTime", "availabilityViewInterval"], "POST getSchedule");
  const { schedules, availabilityViewInterval } = body;
  if (!Array.isArray(schedules) || schedules.length === 0 || !schedules.every((s) => typeof s === "string" && s.trim() !== "")) {
    throw invalid("schedules must be a non-empty list of SMTP addresses.");
  }
  if (schedules.length > MAX_SCHEDULES) throw invalid(`At most ${MAX_SCHEDULES} schedules can be requested at once.`);
  const startMs = parseTime(body.startTime, "startTime");
  const endMs = parseTime(body.endTime, "endTime");
  if (endMs <= startMs) throw invalid("endTime must be after startTime.");
  let intervalMin = DEFAULT_INTERVAL_MIN;
  if (availabilityViewInterval !== undefined) {
    if (typeof availabilityViewInterval !== "number" || !Number.isInteger(availabilityViewInterval) || availabilityViewInterval < 5 || availabilityViewInterval > 1440) {
      throw invalid("availabilityViewInterval must be a whole number of minutes from 5 to 1440.");
    }
    intervalMin = availabilityViewInterval;
  }
  return { schedules: schedules as string[], startMs, endMs, intervalMin };
}

/** `availabilityView` digit per status, and which wins in a slot. */
const VIEW: Record<string, { digit: string; weight: number }> = {
  free: { digit: "0", weight: 0 },
  workingElsewhere: { digit: "4", weight: 1 },
  tentative: { digit: "1", weight: 2 },
  busy: { digit: "2", weight: 3 },
  unknown: { digit: "2", weight: 3 },
  oof: { digit: "3", weight: 4 },
};

const overlaps = (ev: { startMs: number; endMs: number }, startMs: number, endMs: number) => ev.endMs > ev.startMs && ev.startMs < endMs && ev.endMs > startMs;

const WORKING_HOURS = {
  daysOfWeek: ["monday", "tuesday", "wednesday", "thursday", "friday"],
  startTime: "08:00:00.0000000",
  endTime: "17:00:00.0000000",
  timeZone: { name: "UTC" },
};

/**
 * One schedule as `holding` lets the requester see it (`level` from it).
 * The view's first slot starts at `startTime` rounded down to a multiple
 * of the interval (from the epoch); it runs to `endTime`.
 */
export function scheduleInformation(
  scheduleId: string,
  events: StoredEvent[],
  req: ScheduleRequest,
  level: Exclude<ScheduleLevel, "none">,
  holding: Holding,
): Record<string, unknown> {
  const live = events.filter((e) => !e.isCancelled && overlaps(e, req.startMs, req.endMs)).sort((a, b) => a.startMs - b.startMs || a.endMs - b.endMs);
  const step = req.intervalMin * 60_000;
  const first = Math.floor(req.startMs / step) * step;
  const slots = Math.ceil((req.endMs - first) / step);
  let view = "";
  for (let i = 0; i < slots; i++) {
    const s = first + i * step;
    let best = VIEW.free!;
    for (const e of live) {
      const v = VIEW[e.showAs] ?? VIEW.busy!;
      if (v.weight > best.weight && overlaps(e, s, s + step)) best = v;
    }
    view += best.digit;
  }
  const items = live.map((e) => {
    const isPrivate = e.sensitivity === "private";
    const item: Record<string, unknown> = { isPrivate, status: e.showAs };
    if (level === "details" && (!isPrivate || seesPrivate(holding))) {
      item.subject = e.subject;
      item.location = e.location ?? "";
      item.isMeeting = e.attendees.length > 0;
      item.isRecurring = e.type === "occurrence" || e.type === "exception";
      item.isException = e.type === "exception";
    }
    item.start = { dateTime: formatEventDateTime(e.startMs), timeZone: "UTC" };
    item.end = { dateTime: formatEventDateTime(e.endMs), timeZone: "UTC" };
    return item;
  });
  return { scheduleId, availabilityView: view, scheduleItems: items, workingHours: structuredClone(WORKING_HOURS) };
}

/** A schedule the requester can't see. */
export function scheduleError(scheduleId: string, responseCode: string, message: string): Record<string, unknown> {
  return { scheduleId, availabilityView: "", error: { message, responseCode } };
}
