/**
 * The event resource: request bodies to stored events (insert, update and
 * patch share one validation), and stored events back to Google's wire
 * form.
 *
 * Writable fields are modelled one by one; read-only fields a client sends
 * back from a read (`kind`, `etag`, `creator`, attendee `self`...) are
 * ignored, as Google ignores them; anything else is a 501.
 */

import { assertKnownFields, FakeUnimplementedError } from "../../core/errors.ts";
import type { IdGenerator } from "../../core/ids.ts";
import type { CalendarRecord, GoogleCalendarData, StoredAttendee, StoredConference, StoredEvent, StoredTime } from "./data.ts";
import { expand, RecurrenceSyntaxError, RecurrenceUnsupportedError } from "../../shared/recurrence.ts";
import { seriesOf, unsupported } from "./recurring.ts";
import { formatDate, formatDateTime, isoMs, isTimeZone, localToInstant, parseDate, parseInstant, parseLocal } from "./time.ts";
import { badRequest, invalid, required, timeRangeEmpty } from "./wire.ts";

const WRITABLE = [
  "id",
  "status",
  "summary",
  "description",
  "location",
  "colorId",
  "transparency",
  "visibility",
  "guestsCanModify",
  "start",
  "end",
  "attendees",
  "extendedProperties",
  "conferenceData",
  "reminders",
  "eventType",
  "recurrence",
] as const;
/** Read-only fields: ignored when a client sends them back. */
const READ_ONLY = [
  "kind",
  "etag",
  "htmlLink",
  "created",
  "updated",
  "creator",
  "organizer",
  "iCalUID",
  "sequence",
  "hangoutLink",
  "recurringEventId",
  "originalStartTime",
] as const;
const ATTENDEE_FIELDS = ["email", "displayName", "optional", "responseStatus", "comment", "additionalGuests", "organizer", "self", "resource", "id"];
const RESPONSE_STATUSES = new Set(["needsAction", "declined", "tentative", "accepted"]);
const TRANSPARENCIES = new Set(["opaque", "transparent"]);
const VISIBILITIES = new Set(["default", "public", "private", "confidential"]);
const COLOR_IDS = new Set(["1", "2", "3", "4", "5", "6", "7", "8", "9", "10", "11"]);
const EVENT_ID = /^[a-v0-9]{5,1024}$/;
const ADDRESS = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const MEET_ICON = "https://fonts.gstatic.com/s/i/productlogos/meet_2020q4/v6/web-512dp/logo_meet_2020q4_color_2x_web_512dp.png";

type Obj = Record<string, unknown>;

function isObject(v: unknown): v is Obj {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function clone<T>(v: T): T {
  return v === undefined ? v : (JSON.parse(JSON.stringify(v)) as T);
}

/** JSON merge patch as Google's `patch` applies it: objects merge, null removes, arrays replace. */
export function mergePatch(target: Obj, patch: Obj): Obj {
  const out: Obj = { ...target };
  for (const [key, value] of Object.entries(patch)) {
    if (value === null) delete out[key];
    else if (isObject(value) && isObject(out[key])) out[key] = mergePatch(out[key] as Obj, value);
    else out[key] = clone(value);
  }
  return out;
}

export type WriteMode = "insert" | "update" | "patch";

export interface WriteContext {
  mode: WriteMode;
  where: string;
  calendar: CalendarRecord;
  /** 1 when the request said `conferenceDataVersion=1`. */
  conferenceDataVersion: 0 | 1;
  existing?: StoredEvent;
  ids: IdGenerator;
}

/** The fields of a stored event a write decides. */
export type EventFields = Pick<
  StoredEvent,
  | "status"
  | "summary"
  | "description"
  | "location"
  | "colorId"
  | "transparency"
  | "visibility"
  | "guestsCanModify"
  | "start"
  | "end"
  | "attendees"
  | "extendedProperties"
  | "conference"
  | "recurrence"
> & { id?: string };

function optionalString(r: Obj, key: string): string | undefined {
  const v = r[key];
  if (v === undefined || v === null) return undefined;
  if (typeof v !== "string") throw badRequest(`Invalid value for: ${key}`);
  return v;
}

function parseTime(raw: unknown, which: "start" | "end", calendarTz: string): StoredTime {
  if (raw === undefined || raw === null) throw required(`Missing ${which} time.`);
  if (!isObject(raw)) throw badRequest();
  assertKnownFields(raw, ["dateTime", "date", "timeZone"], `event ${which}`);
  const { dateTime, date, timeZone } = raw;
  if (timeZone !== undefined && (typeof timeZone !== "string" || !isTimeZone(timeZone))) {
    throw invalid(`Invalid time zone definition for ${which} time.`);
  }
  if (dateTime !== undefined && date !== undefined) throw badRequest();
  if (date !== undefined) {
    const d = typeof date === "string" ? parseDate(date) : null;
    if (!d) throw invalid(`Invalid ${which} time.`);
    return { ms: localToInstant(d, calendarTz), date: formatDate(d) };
  }
  if (dateTime === undefined) throw required(`Missing ${which} time.`);
  if (typeof dateTime !== "string") throw invalid(`Invalid ${which} time.`);
  const tz = timeZone as string | undefined;
  const instant = parseInstant(dateTime);
  if (instant !== null) return { ms: instant, ...(tz !== undefined ? { timeZone: tz } : {}) };
  const local = parseLocal(dateTime);
  if (!local) throw invalid(`Invalid ${which} time.`);
  if (tz === undefined) throw required(`Missing time zone definition for ${which} time.`);
  return { ms: localToInstant(local, tz), timeZone: tz };
}

function parseAttendees(raw: unknown, where: string): StoredAttendee[] | undefined {
  if (raw === undefined || raw === null) return undefined;
  if (!Array.isArray(raw)) throw badRequest();
  const out: StoredAttendee[] = [];
  for (const a of raw) {
    if (!isObject(a)) throw badRequest();
    assertKnownFields(a, ATTENDEE_FIELDS, `${where} attendees[]`);
    if (a.email === undefined || a.email === null || a.email === "") throw required("Missing attendee email.");
    if (typeof a.email !== "string" || !ADDRESS.test(a.email.trim())) throw invalid("Invalid attendee email.");
    const email = a.email.trim().toLowerCase();
    if (out.some((o) => o.email === email)) continue;
    const status = a.responseStatus ?? "needsAction";
    if (typeof status !== "string" || !RESPONSE_STATUSES.has(status)) throw invalid("Invalid attendee response status.");
    const attendee: StoredAttendee = { email, responseStatus: status as StoredAttendee["responseStatus"] };
    if (a.displayName !== undefined && a.displayName !== null) {
      if (typeof a.displayName !== "string") throw badRequest();
      attendee.displayName = a.displayName;
    }
    if (a.optional !== undefined && a.optional !== null) {
      if (typeof a.optional !== "boolean") throw badRequest();
      if (a.optional) attendee.optional = true;
    }
    if (a.comment !== undefined && a.comment !== null) {
      if (typeof a.comment !== "string") throw badRequest();
      attendee.comment = a.comment;
    }
    if (a.additionalGuests !== undefined && a.additionalGuests !== null) {
      if (!Number.isInteger(a.additionalGuests) || (a.additionalGuests as number) < 0) throw badRequest();
      if ((a.additionalGuests as number) > 0) attendee.additionalGuests = a.additionalGuests as number;
    }
    out.push(attendee);
  }
  return out.length > 0 ? out : undefined;
}

function parseProperties(raw: unknown, where: string): StoredEvent["extendedProperties"] {
  if (raw === undefined || raw === null) return undefined;
  if (!isObject(raw)) throw badRequest();
  assertKnownFields(raw, ["private", "shared"], `${where} extendedProperties`);
  const out: NonNullable<StoredEvent["extendedProperties"]> = {};
  for (const side of ["private", "shared"] as const) {
    const map = raw[side];
    if (map === undefined || map === null) continue;
    if (!isObject(map)) throw badRequest();
    const props: Record<string, string> = {};
    for (const [k, v] of Object.entries(map)) {
      if (v === null) continue;
      if (typeof v !== "string") throw badRequest(`Invalid extended property value for ${k}.`);
      props[k] = v;
    }
    out[side] = props;
  }
  return out.private === undefined && out.shared === undefined ? undefined : out;
}

/**
 * A write's `recurrence`: one `RRULE` and any `EXDATE` lines, on a timed
 * series that names its zone (Google expands in `start.timeZone`). Lines
 * that don't parse are Google's 400; ones the fake doesn't model, a 501.
 */
function parseRecurrence(raw: unknown, ctx: WriteContext, start: StoredTime, end: StoredTime): string[] | undefined {
  if (raw === undefined || raw === null) return undefined;
  if (ctx.existing?.recurringEventId !== undefined) throw unsupported(`on an instance of a recurring event (${ctx.where})`);
  if (!Array.isArray(raw) || raw.some((l) => typeof l !== "string")) throw badRequest();
  const lines = raw as string[];
  if (lines.length === 0) return undefined;
  if (start.date === undefined && start.timeZone === undefined) throw required("Missing time zone definition for start time.");
  try {
    const series = seriesOf({ start, end, recurrence: lines }, ctx.calendar.timeZone);
    // Expanding the first occurrence checks it is one of the rule's.
    expand(series, start.ms, start.ms + 1);
  } catch (err) {
    if (err instanceof RecurrenceSyntaxError) throw invalid("Invalid recurrence rule.");
    if (err instanceof RecurrenceUnsupportedError) throw unsupported(err.message);
    throw err;
  }
  return [...lines];
}

function meetCode(ids: IdGenerator): string {
  const t = ids.token("google.calendar.meet", { length: 10, alphabet: "abcdefghijklmnopqrstuvwxyz" });
  return `${t.slice(0, 3)}-${t.slice(3, 7)}-${t.slice(7)}`;
}

function parseConference(raw: unknown, ctx: WriteContext, rendered: unknown): StoredConference | undefined {
  const existing = ctx.existing?.conference;
  // Without conferenceDataVersion=1 Google ignores conference data and keeps what the event had.
  if (ctx.conferenceDataVersion === 0) return ctx.mode === "insert" ? undefined : existing;
  if (raw === undefined || raw === null) return undefined;
  if (existing && JSON.stringify(raw) === JSON.stringify(rendered)) return existing;
  if (!isObject(raw)) throw badRequest();
  assertKnownFields(raw, ["createRequest"], `${ctx.where} conferenceData`);
  const req = raw.createRequest;
  if (!isObject(req)) throw badRequest();
  assertKnownFields(req, ["requestId", "conferenceSolutionKey", "status"], `${ctx.where} conferenceData.createRequest`);
  if (typeof req.requestId !== "string" || req.requestId === "") throw required("Missing conference request id.");
  const key = req.conferenceSolutionKey;
  if (!isObject(key) || key.type === undefined) throw required("Missing conference solution key.");
  assertKnownFields(key, ["type"], `${ctx.where} conferenceSolutionKey`);
  if (key.type !== "hangoutsMeet") throw invalid("Invalid conference type value.");
  if (existing && existing.requestId === req.requestId) return existing;
  return { requestId: req.requestId, code: meetCode(ctx.ids) };
}

/** The writable view of a stored event, as a patch merges into it. */
export function editable(event: StoredEvent, data: GoogleCalendarData, calendar: CalendarRecord): Obj {
  const w = render(event, data, calendar);
  const out: Obj = {};
  for (const key of WRITABLE) if (w[key] !== undefined) out[key] = w[key];
  return out;
}

/**
 * Validates a write's resource (for a patch: the existing event merged with
 * the patch) and returns the fields to store. Throws Google's 400s.
 */
export function eventFields(body: unknown, ctx: WriteContext, data: GoogleCalendarData): EventFields {
  if (!isObject(body)) throw badRequest();
  assertKnownFields(body, [...WRITABLE, ...READ_ONLY], ctx.where);
  const existing = ctx.existing;
  if (body.iCalUID !== undefined && body.iCalUID !== existing?.iCalUID) {
    throw new FakeUnimplementedError({ kind: "body_field", field: "iCalUID", what: `body field "iCalUID" on ${ctx.where} (set by import, not modelled)` });
  }
  const write: Obj = {};
  for (const key of WRITABLE) if (body[key] !== undefined) write[key] = body[key];
  let r: Obj = write;
  let renderedConference: unknown;
  if (existing) {
    const current = editable(existing, data, ctx.calendar);
    renderedConference = current.conferenceData;
    if (ctx.mode === "patch") r = mergePatch(current, write);
  }

  // An instance's own id (`<master>_<start>`) isn't one a client could choose, but sending it back is fine.
  if (r.id !== undefined && r.id !== null && !(existing && r.id === existing.id)) {
    if (typeof r.id !== "string" || !EVENT_ID.test(r.id)) throw invalid("Invalid resource id value.");
    if (existing && r.id !== existing.id) throw invalid("Invalid resource id value.");
  }
  const status = r.status ?? "confirmed";
  if (status === "cancelled") {
    throw new FakeUnimplementedError({ kind: "behaviour", what: `status "cancelled" on ${ctx.where} (cancel by delete)` });
  }
  if (status !== "confirmed" && status !== "tentative") throw invalid("Invalid value for: status");
  if (r.reminders !== undefined && JSON.stringify(r.reminders) !== '{"useDefault":true}') {
    throw new FakeUnimplementedError({ kind: "body_field", field: "reminders", what: `custom reminders on ${ctx.where}` });
  }
  if (r.eventType !== undefined && r.eventType !== "default") {
    throw new FakeUnimplementedError({ kind: "body_field", field: "eventType", what: `eventType ${JSON.stringify(r.eventType)} on ${ctx.where}` });
  }

  const colorId = optionalString(r, "colorId");
  if (colorId !== undefined && !COLOR_IDS.has(colorId)) throw invalid("Invalid color id.");
  const transparency = optionalString(r, "transparency");
  if (transparency !== undefined && !TRANSPARENCIES.has(transparency)) throw invalid("Invalid value for: transparency");
  const visibility = optionalString(r, "visibility");
  if (visibility !== undefined && !VISIBILITIES.has(visibility)) throw invalid("Invalid value for: visibility");
  let guestsCanModify: boolean | undefined;
  if (r.guestsCanModify !== undefined && r.guestsCanModify !== null) {
    if (typeof r.guestsCanModify !== "boolean") throw badRequest();
    guestsCanModify = r.guestsCanModify;
  }

  const start = parseTime(r.start, "start", ctx.calendar.timeZone);
  const end = parseTime(r.end, "end", ctx.calendar.timeZone);
  if ((start.date === undefined) !== (end.date === undefined)) {
    throw badRequest("Start and end times must either both be date or both be dateTime.");
  }
  if (end.ms < start.ms || (start.date !== undefined && end.ms === start.ms)) throw timeRangeEmpty();

  const fields: EventFields = {
    status: status as StoredEvent["status"],
    start,
    end,
  };
  if (typeof r.id === "string") fields.id = r.id;
  const summary = optionalString(r, "summary");
  if (summary !== undefined) fields.summary = summary;
  const description = optionalString(r, "description");
  if (description !== undefined) fields.description = description;
  const location = optionalString(r, "location");
  if (location !== undefined) fields.location = location;
  if (colorId !== undefined) fields.colorId = colorId;
  if (transparency !== undefined) fields.transparency = transparency as StoredEvent["transparency"] & string;
  if (visibility !== undefined) fields.visibility = visibility as StoredEvent["visibility"] & string;
  if (guestsCanModify !== undefined) fields.guestsCanModify = guestsCanModify;
  const attendees = parseAttendees(r.attendees, ctx.where);
  if (attendees) fields.attendees = attendees;
  const extendedProperties = parseProperties(r.extendedProperties, ctx.where);
  if (extendedProperties) fields.extendedProperties = extendedProperties;
  const conference = parseConference(r.conferenceData, ctx, renderedConference);
  if (conference) fields.conference = conference;
  const recurrence = parseRecurrence(r.recurrence, ctx, start, end);
  if (recurrence) fields.recurrence = recurrence;
  return fields;
}

/** True when a change moves the event or its place (Google bumps `sequence`). */
export function significantChange(before: StoredEvent, after: EventFields): boolean {
  return (
    before.start.ms !== after.start.ms ||
    before.end.ms !== after.end.ms ||
    (before.location ?? "") !== (after.location ?? "") ||
    JSON.stringify(before.recurrence ?? null) !== JSON.stringify(after.recurrence ?? null)
  );
}

function renderTime(t: StoredTime, calendarTz: string): Obj {
  if (t.date !== undefined) return { date: t.date };
  if (t.timeZone !== undefined) return { dateTime: formatDateTime(t.ms, t.timeZone), timeZone: t.timeZone };
  return { dateTime: formatDateTime(t.ms, calendarTz) };
}

function base64(text: string): string {
  const bytes = new TextEncoder().encode(text);
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary).replace(/=+$/, "");
}

/** Google's event resource, as it appears on `calendar`. */
export function render(event: StoredEvent, data: GoogleCalendarData, calendar: CalendarRecord): Obj {
  const owner = data.owner(calendar);
  const calendarId = data.calendarId(calendar);
  const ownerAddress = owner?.address ?? calendarId;
  // A gone account shows its ref, which is never an owner's address.
  const organizerEmail = data.account(event.organizerRef)?.address ?? event.organizerRef;
  const creatorEmail = data.account(event.creatorRef)?.address ?? event.creatorRef;
  const person = (email: string) => (email === ownerAddress ? { email, self: true } : { email });

  const out: Obj = {
    kind: "calendar#event",
    etag: `"${event.updatedMs * 1000 + (event.rev % 1000)}"`,
    id: event.id,
    status: event.status,
    htmlLink: `https://www.google.com/calendar/event?eid=${base64(`${event.id} ${calendarId}`)}`,
    created: isoMs(event.createdMs),
    updated: isoMs(event.updatedMs),
  };
  if (event.summary !== undefined) out.summary = event.summary;
  if (event.description !== undefined) out.description = event.description;
  if (event.location !== undefined) out.location = event.location;
  if (event.colorId !== undefined) out.colorId = event.colorId;
  out.creator = person(creatorEmail);
  out.organizer = person(organizerEmail);
  out.start = renderTime(event.start, calendar.timeZone);
  out.end = renderTime(event.end, calendar.timeZone);
  if (event.recurrence !== undefined) out.recurrence = [...event.recurrence];
  if (event.recurringEventId !== undefined) out.recurringEventId = event.recurringEventId;
  if (event.originalStart !== undefined) out.originalStartTime = renderTime(event.originalStart, calendar.timeZone);
  if (event.transparency !== undefined && event.transparency !== "opaque") out.transparency = event.transparency;
  if (event.visibility !== undefined && event.visibility !== "default") out.visibility = event.visibility;
  out.iCalUID = event.iCalUID;
  out.sequence = event.sequence;
  if (event.attendees) {
    out.attendees = event.attendees.map((a) => {
      const r: Obj = { email: a.email };
      if (a.displayName !== undefined) r.displayName = a.displayName;
      if (a.email === organizerEmail) r.organizer = true;
      if (a.email === ownerAddress) r.self = true;
      if (a.optional) r.optional = true;
      r.responseStatus = a.responseStatus;
      if (a.comment !== undefined) r.comment = a.comment;
      if (a.additionalGuests !== undefined) r.additionalGuests = a.additionalGuests;
      return r;
    });
  }
  if (event.conference) {
    const uri = `https://meet.google.com/${event.conference.code}`;
    out.hangoutLink = uri;
    out.conferenceData = {
      createRequest: {
        requestId: event.conference.requestId,
        conferenceSolutionKey: { type: "hangoutsMeet" },
        status: { statusCode: "success" },
      },
      entryPoints: [{ entryPointType: "video", uri, label: `meet.google.com/${event.conference.code}` }],
      conferenceSolution: { key: { type: "hangoutsMeet" }, name: "Google Meet", iconUri: MEET_ICON },
      conferenceId: event.conference.code,
    };
  }
  if (event.guestsCanModify !== undefined) out.guestsCanModify = event.guestsCanModify;
  out.reminders = { useDefault: true };
  if (event.extendedProperties) out.extendedProperties = clone(event.extendedProperties);
  out.eventType = "default";
  return out;
}

/** The minimal form Google gives a deleted event it no longer holds. */
export function renderGone(id: string): Obj {
  return { kind: "calendar#event", etag: '"0"', id, status: "cancelled" };
}
