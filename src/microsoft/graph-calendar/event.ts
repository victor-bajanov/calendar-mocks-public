/**
 * The stored form of a Graph calendar event, the parsing of the event
 * bodies `POST /events` and `PATCH /events/{id}` take, and the rendering of
 * an event in Graph's JSON shape.
 *
 * A stored event belongs to one mailbox. A meeting is a copy per mailbox
 * linked by `iCalUId` (the `graph-attendees` module keeps the attendee
 * copies; this one stores each copy and its attendee list).
 */

import { assertKnownFields, FakeUnimplementedError } from "../../core/errors.ts";
import { localToInstant, validFields } from "../../shared/zone.ts";
import { isUtc, modelledZone, parseRecurrence, renderRecurrence, type GraphRecurrence } from "./recurrence.ts";
import { formatEventDateTime, formatTimestamp, GraphInputError, IMMUTABLE_ID_PREFIX, NO_RESPONSE_TIME, parseGraphDateTime, REST_ID_PREFIX, type Prefs } from "./wire.ts";

export const SHOW_AS = ["free", "tentative", "busy", "oof", "workingElsewhere", "unknown"] as const;
export const SENSITIVITY = ["normal", "personal", "private", "confidential"] as const;
export const ATTENDEE_TYPES = ["required", "optional", "resource"] as const;
export const RESPONSES = ["none", "organizer", "tentativelyAccepted", "accepted", "declined", "notResponded"] as const;

export interface GraphAttendee {
  type: string;
  status: { response: string; time: string };
  emailAddress: { name: string; address: string };
}

export interface ExtendedProperty {
  id: string;
  value: string;
}

export interface StoredEvent {
  immutableId: string;
  restId: string;
  changeKey: string;
  iCalUId: string;
  createdMs: number;
  modifiedMs: number;
  subject: string;
  body: { contentType: "text" | "html"; content: string };
  startMs: number;
  endMs: number;
  isAllDay: boolean;
  /** `location.displayName`, or null for none. */
  location: string | null;
  showAs: string;
  sensitivity: string;
  categories: string[];
  isCancelled: boolean;
  isOrganizer: boolean;
  organizer: { name: string; address: string };
  responseStatus: { response: string; time: string };
  attendees: GraphAttendee[];
  isOnlineMeeting: boolean;
  onlineMeetingProvider: string;
  joinUrl: string | null;
  transactionId: string | null;
  extendedProperties: ExtendedProperty[];
  /** The IANA zone `start` named; absent: UTC. */
  timeZone?: string;
  /** The zone `end` named; absent: UTC. */
  endTimeZone?: string;
  /** Absent: `singleInstance`. Occurrences are never stored (recurrence.ts). */
  type?: "singleInstance" | "seriesMaster" | "occurrence" | "exception";
  /** A series master's recurrence. */
  recurrence?: GraphRecurrence;
  /** A series master's deleted occurrences, by local date. */
  cancelledDates?: string[];
  /** An occurrence or exception: its master's immutable id. */
  seriesMasterId?: string;
  /** An occurrence or exception: the start the series gave it. */
  originalStartMs?: number;
  /** An occurrence or exception: the master's iCalUId (Graph's `uid`). */
  seriesUid?: string;
}

/** An event body's fields, normalised. Absent means "not given". */
export interface EventFields {
  subject?: string;
  body?: { contentType: "text" | "html"; content: string };
  startMs?: number;
  endMs?: number;
  /** The zones `start` and `end` named (UTC: undefined). */
  timeZone?: string | undefined;
  endTimeZone?: string | undefined;
  isAllDay?: boolean;
  location?: string | null;
  showAs?: string;
  sensitivity?: string;
  categories?: string[];
  attendees?: GraphAttendee[];
  isOnlineMeeting?: boolean;
  onlineMeetingProvider?: string;
  transactionId?: string;
  extendedProperties?: ExtendedProperty[];
  recurrence?: GraphRecurrence;
  /** The body said `recurrence: null`. */
  recurrenceRemoved?: boolean;
  /** The range's `recurrenceTimeZone`, when given. */
  recurrenceZone?: string;
}

/** Fields a body may carry. Anything else is a 501. */
export const WRITABLE_FIELDS = [
  "subject",
  "body",
  "start",
  "end",
  "isAllDay",
  "location",
  "showAs",
  "sensitivity",
  "categories",
  "attendees",
  "isOnlineMeeting",
  "onlineMeetingProvider",
  "transactionId",
  "singleValueExtendedProperties",
  "recurrence",
] as const;

/** `String {guid} Name x` (the only extended-property kind modelled). */
const PROPERTY_ID = /^String \{[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}\} Name \S.*$/i;

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function invalid(message: string): GraphInputError {
  return new GraphInputError("ErrorInvalidRequest", message);
}

function str(v: unknown, field: string): string {
  if (typeof v !== "string") throw invalid(`Property '${field}' must be a string.`);
  return v;
}

function bool(v: unknown, field: string): boolean {
  if (typeof v !== "boolean") throw invalid(`Property '${field}' must be a boolean.`);
  return v;
}

function oneOf(v: unknown, field: string, allowed: readonly string[]): string {
  const s = str(v, field);
  if (!allowed.includes(s)) throw invalid(`Property '${field}' has an invalid value '${s}'.`);
  return s;
}

const LOCAL = /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)(?::(\d\d)(?:\.\d{1,7})?)?$/;

/**
 * A `dateTimeTimeZone`: UTC, or an IANA zone (the wall time read in it;
 * Graph takes both IANA and Windows names, the fake models IANA only).
 */
function dateTimeZone(v: unknown, field: string, where: string): { ms: number; zone: string | undefined } {
  if (!isObj(v)) throw invalid(`Property '${field}' must be a dateTimeTimeZone.`);
  assertKnownFields(v, ["dateTime", "timeZone"], `${where} ${field}`);
  const tz = v.timeZone === undefined ? "UTC" : str(v.timeZone, `${field}.timeZone`);
  if (!modelledZone(tz)) {
    throw new FakeUnimplementedError({ kind: "behaviour", what: `${field}.timeZone ${JSON.stringify(tz)} on ${where} (only UTC and IANA zones are modelled)` });
  }
  const text = str(v.dateTime, `${field}.dateTime`);
  const bad = () => invalid(`Cannot convert the literal '${text}' to the expected type 'Edm.DateTimeOffset'.`);
  const local = isUtc(tz) ? null : LOCAL.exec(text.trim());
  if (local) {
    const t = { y: +local[1]!, mo: +local[2]!, d: +local[3]!, h: +local[4]!, mi: +local[5]!, s: +(local[6] ?? 0) };
    if (!validFields(t)) throw bad();
    return { ms: localToInstant(t, tz), zone: tz };
  }
  const ms = parseGraphDateTime(text);
  if (Number.isNaN(ms)) throw bad();
  return { ms, zone: isUtc(tz) ? undefined : tz };
}

function attendee(v: unknown, where: string): GraphAttendee {
  if (!isObj(v)) throw invalid("An attendee must be an object.");
  assertKnownFields(v, ["emailAddress", "type"], `${where} attendees[]`);
  if (!isObj(v.emailAddress)) throw invalid("An attendee needs an emailAddress.");
  assertKnownFields(v.emailAddress, ["address", "name"], `${where} attendees[].emailAddress`);
  const address = str(v.emailAddress.address, "emailAddress.address");
  const name = v.emailAddress.name === undefined ? address : str(v.emailAddress.name, "emailAddress.name");
  const type = v.type === undefined ? "required" : oneOf(v.type, "type", ATTENDEE_TYPES);
  return { type, status: { response: "none", time: NO_RESPONSE_TIME }, emailAddress: { name, address } };
}

/** Parses an event body. Graph's 400s are `GraphInputError`s; unmodelled fields are 501s. */
export function parseEventFields(body: unknown, where: string): EventFields {
  if (!isObj(body)) throw new GraphInputError("BadRequest", "Empty Payload. JSON content expected.");
  assertKnownFields(body, WRITABLE_FIELDS, where);
  const f: EventFields = {};
  if (body.subject !== undefined) f.subject = str(body.subject, "subject");
  if (body.body !== undefined) {
    if (!isObj(body.body)) throw invalid("Property 'body' must be an itemBody.");
    assertKnownFields(body.body, ["contentType", "content"], `${where} body`);
    const contentType = body.body.contentType === undefined ? "text" : oneOf(body.body.contentType, "body.contentType", ["text", "html"]);
    f.body = { contentType: contentType as "text" | "html", content: body.body.content === undefined ? "" : str(body.body.content, "body.content") };
  }
  if (body.start !== undefined) {
    const t = dateTimeZone(body.start, "start", where);
    f.startMs = t.ms;
    f.timeZone = t.zone;
  }
  if (body.end !== undefined) {
    const t = dateTimeZone(body.end, "end", where);
    f.endMs = t.ms;
    f.endTimeZone = t.zone;
  }
  if (body.isAllDay !== undefined) f.isAllDay = bool(body.isAllDay, "isAllDay");
  if (body.location !== undefined) {
    if (body.location === null) f.location = null;
    else {
      if (!isObj(body.location)) throw invalid("Property 'location' must be a location.");
      assertKnownFields(body.location, ["displayName"], `${where} location`);
      const name = body.location.displayName === undefined ? "" : str(body.location.displayName, "location.displayName");
      f.location = name === "" ? null : name;
    }
  }
  if (body.showAs !== undefined) f.showAs = oneOf(body.showAs, "showAs", SHOW_AS);
  if (body.sensitivity !== undefined) f.sensitivity = oneOf(body.sensitivity, "sensitivity", SENSITIVITY);
  if (body.categories !== undefined) {
    if (!Array.isArray(body.categories)) throw invalid("Property 'categories' must be a collection of strings.");
    f.categories = body.categories.map((c) => str(c, "categories[]"));
  }
  if (body.attendees !== undefined) {
    if (!Array.isArray(body.attendees)) throw invalid("Property 'attendees' must be a collection.");
    f.attendees = body.attendees.map((a) => attendee(a, where));
  }
  if (body.isOnlineMeeting !== undefined) f.isOnlineMeeting = bool(body.isOnlineMeeting, "isOnlineMeeting");
  if (body.onlineMeetingProvider !== undefined) {
    const p = str(body.onlineMeetingProvider, "onlineMeetingProvider");
    if (p !== "teamsForBusiness") {
      throw new FakeUnimplementedError({ kind: "behaviour", what: `onlineMeetingProvider ${JSON.stringify(p)} on ${where} (only teamsForBusiness is modelled)` });
    }
    f.onlineMeetingProvider = p;
  }
  if (body.transactionId !== undefined && body.transactionId !== null) f.transactionId = str(body.transactionId, "transactionId");
  if (body.singleValueExtendedProperties !== undefined) {
    if (!Array.isArray(body.singleValueExtendedProperties)) throw invalid("Property 'singleValueExtendedProperties' must be a collection.");
    f.extendedProperties = body.singleValueExtendedProperties.map((p) => {
      if (!isObj(p)) throw invalid("An extended property must be an object.");
      assertKnownFields(p, ["id", "value"], `${where} singleValueExtendedProperties[]`);
      const id = str(p.id, "singleValueExtendedProperties[].id");
      if (!PROPERTY_ID.test(id)) {
        throw new FakeUnimplementedError({ kind: "behaviour", what: `extended property id ${JSON.stringify(id)} on ${where} (only "String {guid} Name x" is modelled)` });
      }
      return { id, value: str(p.value, "singleValueExtendedProperties[].value") };
    });
  }
  if (body.recurrence === null) f.recurrenceRemoved = true;
  if (body.recurrence !== undefined && body.recurrence !== null) {
    const r = parseRecurrence(body.recurrence, where);
    f.recurrence = r.recurrence;
    if (r.zone !== undefined) f.recurrenceZone = r.zone;
  }
  return f;
}

/** Upserts `incoming` into `current` by id (case-insensitive), keeping order. */
export function mergeProperties(current: ExtendedProperty[], incoming: ExtendedProperty[]): ExtendedProperty[] {
  const out = current.map((p) => ({ ...p }));
  for (const p of incoming) {
    const at = out.findIndex((q) => q.id.toLowerCase() === p.id.toLowerCase());
    if (at >= 0) out[at] = { id: out[at]!.id, value: p.value };
    else out.push({ ...p });
  }
  return out;
}

/** Event properties, in Graph's order. `$select` takes exactly these. */
export const EVENT_PROPERTIES = [
  "id",
  "createdDateTime",
  "lastModifiedDateTime",
  "changeKey",
  "categories",
  "transactionId",
  "originalStartTimeZone",
  "originalEndTimeZone",
  "iCalUId",
  "uid",
  "reminderMinutesBeforeStart",
  "isReminderOn",
  "hasAttachments",
  "subject",
  "bodyPreview",
  "importance",
  "sensitivity",
  "isAllDay",
  "isCancelled",
  "isOrganizer",
  "responseRequested",
  "seriesMasterId",
  "showAs",
  "type",
  "webLink",
  "onlineMeetingUrl",
  "isOnlineMeeting",
  "onlineMeetingProvider",
  "allowNewTimeProposals",
  "isDraft",
  "hideAttendees",
  "responseStatus",
  "body",
  "start",
  "end",
  "location",
  "locations",
  "recurrence",
  "attendees",
  "organizer",
  "onlineMeeting",
] as const;

function escapeHtml(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

function htmlToText(html: string): string {
  return html
    .replace(/<(br|\/p|\/div)\s*\/?>/gi, "\n")
    .replace(/<[^>]*>/g, "")
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&amp;/g, "&")
    .trim();
}

function bodyAs(ev: StoredEvent, type: "text" | "html"): { contentType: string; content: string } {
  if (ev.body.contentType === type) return { contentType: type, content: ev.body.content };
  if (type === "text") return { contentType: "text", content: htmlToText(ev.body.content) };
  const content = ev.body.content === "" ? "" : `<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"></head><body>${escapeHtml(ev.body.content)}</body></html>`;
  return { contentType: "html", content };
}

function locationJson(name: string | null): Record<string, unknown> {
  return name === null
    ? { displayName: "", locationType: "default", uniqueIdType: "unknown", address: {}, coordinates: {} }
    : { displayName: name, locationType: "default", uniqueId: name, uniqueIdType: "private" };
}

export interface RenderOptions {
  prefs: Prefs;
  /** `$select`, or null for every property. */
  select: ReadonlySet<string> | null;
  /** Extended-property ids `$expand` names, lowercased, or null for none. */
  expand: ReadonlySet<string> | null;
  /** The mailbox is a personal account (the web link's host). */
  personal: boolean;
}

export function eventId(ev: Pick<StoredEvent, "immutableId" | "restId">, prefs: Prefs): string {
  return prefs.immutableIds ? ev.immutableId : ev.restId;
}

/** An event in Graph's JSON shape. */
export function renderEvent(ev: StoredEvent, options: RenderOptions): Record<string, unknown> {
  const id = eventId(ev, options.prefs);
  const text = bodyAs(ev, "text").content;
  const props: Record<(typeof EVENT_PROPERTIES)[number], unknown> = {
    id,
    createdDateTime: formatTimestamp(ev.createdMs),
    lastModifiedDateTime: formatTimestamp(ev.modifiedMs),
    changeKey: ev.changeKey,
    categories: [...ev.categories],
    transactionId: ev.transactionId,
    originalStartTimeZone: ev.timeZone ?? "UTC",
    originalEndTimeZone: ev.endTimeZone ?? "UTC",
    iCalUId: ev.iCalUId,
    uid: ev.seriesUid ?? ev.iCalUId,
    reminderMinutesBeforeStart: 15,
    isReminderOn: true,
    hasAttachments: false,
    subject: ev.subject,
    bodyPreview: text.slice(0, 255),
    importance: "normal",
    sensitivity: ev.sensitivity,
    isAllDay: ev.isAllDay,
    isCancelled: ev.isCancelled,
    isOrganizer: ev.isOrganizer,
    responseRequested: true,
    seriesMasterId: ev.seriesMasterId === undefined ? null : options.prefs.immutableIds ? ev.seriesMasterId : `${REST_ID_PREFIX}${ev.seriesMasterId.slice(IMMUTABLE_ID_PREFIX.length)}`,
    showAs: ev.showAs,
    type: ev.type ?? "singleInstance",
    webLink: `https://${options.personal ? "outlook.live.com" : "outlook.office365.com"}/owa/?itemid=${encodeURIComponent(ev.restId)}&exvsurl=1&path=/calendar/item`,
    onlineMeetingUrl: null,
    isOnlineMeeting: ev.isOnlineMeeting,
    onlineMeetingProvider: ev.onlineMeetingProvider,
    allowNewTimeProposals: true,
    isDraft: false,
    hideAttendees: false,
    responseStatus: { ...ev.responseStatus },
    body: bodyAs(ev, options.prefs.bodyType ?? "html"),
    start: { dateTime: formatEventDateTime(ev.startMs), timeZone: "UTC" },
    end: { dateTime: formatEventDateTime(ev.endMs), timeZone: "UTC" },
    location: locationJson(ev.location),
    locations: ev.location === null ? [] : [locationJson(ev.location)],
    recurrence: renderRecurrence(ev),
    attendees: ev.attendees.map((a) => ({ type: a.type, status: { ...a.status }, emailAddress: { ...a.emailAddress } })),
    organizer: { emailAddress: { name: ev.organizer.name, address: ev.organizer.address } },
    onlineMeeting: ev.joinUrl === null ? null : { joinUrl: ev.joinUrl },
  };
  const out: Record<string, unknown> = { "@odata.etag": `W/"${ev.changeKey}"` };
  for (const name of EVENT_PROPERTIES) {
    if (name === "id" || options.select === null || options.select.has(name)) out[name] = props[name];
  }
  if (options.expand !== null) {
    const matched = ev.extendedProperties.filter((p) => options.expand!.has(p.id.toLowerCase())).map((p) => ({ ...p }));
    if (matched.length > 0) out.singleValueExtendedProperties = matched;
  }
  return out;
}
