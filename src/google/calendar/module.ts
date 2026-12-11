/**
 * Google Calendar API v3 (`www.googleapis.com/calendar/v3`): events list,
 * insert, get, patch, update and delete; `freeBusy` over the calendars the
 * caller can see; the caller's calendar list. Authenticated with the OAuth
 * module's bearer tokens (`googleBearer`), so mount it after `google.oauth`.
 *
 * Data lives in the shared `googleCalendarData` service (see data.ts),
 * which later modules extend: access rules, change listeners, calendar-list
 * entries.
 *
 * Seed section `googleCalendar`:
 * `{calendars: [{account, timeZone?, summary?}], events: [{calendar, ...event}]}`,
 * where `calendar` is the owner's address and the rest is an insert body.
 *
 * Recurring events (daily and weekly series, their instances, exceptions
 * and cancelled instances): see recurring.ts.
 *
 * Quirks `sync_token_gone`, `throttle` and `calendar_write_rejected`: see
 * quirks.ts.
 */

import { ALPHABETS } from "../../core/ids.ts";
import { assertKnownFields, json } from "../../core/errors.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import type { Account, Json } from "../../core/store.ts";
import { PageTokenError, SyncTokenError, type ChangeKind } from "../../shared/changelog.ts";
import { quirks } from "../../shared/quirks.ts";
import { decodeToken, encodeToken } from "../../shared/tokens.ts";
import { googleBearer, type GoogleBearerIdentity } from "../oauth/bearer.ts";
import { atLeast, googleCalendarData, PROVIDER, type CalendarRecord, type CalendarRole, type GoogleCalendarData, type StoredEvent } from "./data.ts";
import { applyFields, FieldsSyntaxError, parseFields } from "./fields.ts";
import { defineCalendarQuirks } from "./quirks.ts";
import { isMaster, seriesOverlaps, seriesShapeChanged, unsupported } from "./recurring.ts";
import { eventFields, render, renderGone, significantChange, type WriteMode } from "./resource.ts";
import { formatDateTime, isoMs, isTimeZone, parseInstant } from "./time.ts";
import {
  apiError,
  badRequest,
  deleted,
  duplicate,
  fullSyncRequired,
  invalid,
  invalidFields,
  invalidParameter,
  notFound,
  required,
  timeRangeEmpty,
  writerAccessRequired,
} from "./wire.ts";

export const HOST = "www.googleapis.com";
const BASE = "/calendar/v3";

const S = "https://www.googleapis.com/auth/";
const OWNED = `${S}calendar.events.owned`;
/** Scopes per the Calendar API reference, limited to the ones the OAuth fake models. */
const READ_SCOPES = [`${S}calendar`, `${S}calendar.readonly`, `${S}calendar.events`, `${S}calendar.events.readonly`, OWNED];
const WRITE_SCOPES = [`${S}calendar`, `${S}calendar.events`, OWNED];
const FREEBUSY_SCOPES = [`${S}calendar`, `${S}calendar.readonly`, `${S}calendar.freebusy`];
const LIST_SCOPES = [`${S}calendar`, `${S}calendar.readonly`, `${S}calendar.calendarlist`, `${S}calendar.calendarlist.readonly`];

const SEND_UPDATES = new Set(["all", "externalOnly", "none"]);
const MAX_RESULTS = 2500;
const DEFAULT_RESULTS = 250;
/** Parameters Google refuses next to a sync token. */
const NOT_WITH_SYNC_TOKEN = ["iCalUID", "orderBy", "privateExtendedProperty", "q", "sharedExtendedProperty", "timeMin", "timeMax", "updatedMin"];

type Obj = Record<string, unknown>;

/** Responds with `body` reduced to the request's `fields`, if any. */
function respond(url: URL, body: Obj, status = 200): Response {
  const fields = url.searchParams.get("fields");
  if (fields === null || fields === "") return json(body, { status });
  try {
    return json(applyFields(body, parseFields(fields)), { status });
  } catch (err) {
    if (err instanceof FieldsSyntaxError) throw invalidFields(fields);
    throw err;
  }
}

/** Checks a `fields` value up front, so a bad one fails before any write. */
function checkFields(url: URL): void {
  const fields = url.searchParams.get("fields");
  if (fields === null || fields === "") return;
  try {
    parseFields(fields);
  } catch {
    throw invalidFields(fields);
  }
}

async function jsonBody(request: Request): Promise<unknown> {
  const text = await request.text();
  if (text.trim() === "") return {};
  try {
    return JSON.parse(text) as unknown;
  } catch {
    throw apiError(400, "parseError", "Parse Error");
  }
}

function booleanParam(url: URL, name: string): boolean | undefined {
  const v = url.searchParams.get(name);
  if (v === null) return undefined;
  if (v === "true") return true;
  if (v === "false") return false;
  throw invalidParameter(name, v);
}

function maxResultsParam(url: URL, max: number, fallback: number): number {
  const v = url.searchParams.get("maxResults");
  if (v === null) return fallback;
  if (!/^\d+$/.test(v) || Number(v) < 1) throw invalid(`Invalid value '${v}'. Values must be within the range: [1, ${max}]`);
  return Math.min(Number(v), max);
}

function sendUpdatesParam(url: URL): string | null {
  const v = url.searchParams.get("sendUpdates");
  if (v === null) return null;
  if (!SEND_UPDATES.has(v)) throw invalidParameter("sendUpdates", v);
  return v;
}

function conferenceVersionParam(url: URL): 0 | 1 {
  const v = url.searchParams.get("conferenceDataVersion");
  if (v === null || v === "0") return 0;
  if (v === "1") return 1;
  throw invalid(`Invalid value '${v}'. Values must be within the range: [0, 1]`);
}

function propertyFilters(url: URL, name: string): [string, string][] {
  return url.searchParams.getAll(name).map((c) => {
    const at = c.indexOf("=");
    if (at <= 0) throw badRequest();
    return [c.slice(0, at), c.slice(at + 1)];
  });
}

function instantParam(url: URL, name: string): number | undefined {
  const v = url.searchParams.get(name);
  if (v === null) return undefined;
  const ms = parseInstant(v);
  if (ms === null) throw badRequest();
  return ms;
}

const pad = (n: number, width: number): string => String(n).padStart(width, "0");

/** The query an events list round was started with (carried in its tokens). */
interface ListQuery {
  /** Recurring series as their instances (`singleEvents=true`), else as masters. */
  singleEvents?: boolean;
  timeMin: number | null;
  timeMax: number | null;
  showDeleted: boolean;
  orderBy: "startTime" | "updated" | null;
  q: string | null;
  priv: [string, string][];
  shared: [string, string][];
}

function matches(event: StoredEvent, query: ListQuery, data: GoogleCalendarData, calendar: CalendarRecord): boolean {
  if (event.status === "cancelled" && !query.showDeleted) return false;
  if (isMaster(event) && event.status !== "cancelled") {
    // A series is in the window when one of its instances is.
    if (!seriesOverlaps(event, calendar, query.timeMin, query.timeMax)) return false;
  } else {
    if (query.timeMin !== null && event.end.ms <= query.timeMin) return false;
    if (query.timeMax !== null && event.start.ms >= query.timeMax) return false;
  }
  for (const [k, v] of query.priv) if (event.extendedProperties?.private?.[k] !== v) return false;
  for (const [k, v] of query.shared) if (event.extendedProperties?.shared?.[k] !== v) return false;
  if (query.q !== null) {
    const text = [
      event.summary,
      event.description,
      event.location,
      data.account(event.organizerRef)?.address,
      ...(event.attendees ?? []).flatMap((a) => [a.email, a.displayName]),
    ]
      .filter((s): s is string => typeof s === "string")
      .join(" ")
      .toLowerCase();
    for (const term of query.q.toLowerCase().split(/\s+/).filter((t) => t !== "")) if (!text.includes(term)) return false;
  }
  return true;
}

function sortKey(query: ListQuery): (e: StoredEvent) => string | number {
  return query.orderBy === "updated" ? (e) => `${pad(e.updatedMs, 15)}:${pad(e.rev, 12)}` : (e) => e.start.ms;
}

export const googleCalendar = defineModule({
  name: "google.calendar",
  setup(ctx) {
    const data = googleCalendarData(ctx);
    const bearer = googleBearer(ctx);
    const quirky = defineCalendarQuirks(quirks(ctx), bearer);

    /**
     * The calendar a request names, if the caller may `need` it: no access
     * (or below reader) is Google's 404, read-only access to a write is 403.
     * A token whose only qualifying scope is `calendar.events.owned` reaches
     * the caller's own calendars only.
     */
    const resolve = (who: GoogleBearerIdentity, calendarId: string, need: CalendarRole, scopes: readonly string[]) => {
      const calendar = data.findCalendar(calendarId, who.account);
      let role = calendar ? data.roleOf(who.account, calendar) : null;
      const ownedOnly = scopes.filter((s) => who.scopes.includes(s)).every((s) => s === OWNED);
      if (ownedOnly && role !== "owner") role = null;
      if (!calendar || !atLeast(role, need === "freeBusyReader" ? "freeBusyReader" : "reader")) throw notFound();
      if (need === "writer" && !atLeast(role, "writer")) throw writerAccessRequired();
      return { calendar, role: role as CalendarRole };
    };

    const authed = (request: Request, scopes: readonly string[]) => bearer(request, { anyOf: scopes });

    const newEvent = (calendar: CalendarRecord, fields: ReturnType<typeof eventFields>, creator: Account): StoredEvent => {
      const now = ctx.clock.now();
      const id = fields.id ?? ctx.ids.token("google.calendar.event", { length: 26, alphabet: ALPHABETS.base32hex });
      const { id: _drop, ...rest } = fields;
      return {
        ...rest,
        id,
        calendarKey: calendar.key,
        creatorRef: `${creator.provider}:${creator.subject}`,
        organizerRef: calendar.ownerRef,
        iCalUID: `${id}@google.com`,
        sequence: 0,
        createdMs: now,
        updatedMs: now,
        rev: 0,
      };
    };

    const insertEvent = (calendar: CalendarRecord, body: unknown, creator: Account, version: 0 | 1, where: string): StoredEvent => {
      const fields = eventFields(body, { mode: "insert", where, calendar, conferenceDataVersion: version, ids: ctx.ids }, data);
      if (fields.id !== undefined && data.event(calendar, fields.id)) throw duplicate();
      return newEvent(calendar, fields, creator);
    };

    const eventsPath = `${BASE}/calendars/:calendarId/events`;
    const eventPath = `${eventsPath}/:eventId`;

    ctx.route({
      name: "events.list",
      method: "GET",
      host: HOST,
      path: eventsPath,
      query: [
        "timeMin",
        "timeMax",
        "singleEvents",
        "orderBy",
        "showDeleted",
        "maxResults",
        "pageToken",
        "syncToken",
        "privateExtendedProperty",
        "sharedExtendedProperty",
        "q",
        "fields",
      ],
      handler: (rctx) => {
        const { request, url, params } = rctx;
        const who = authed(request, READ_SCOPES);
        const { calendar, role } = resolve(who, params.calendarId!, "reader", READ_SCOPES);
        checkFields(url);
        const sp = url.searchParams;
        const syncToken = sp.get("syncToken");
        const pageToken = sp.get("pageToken");
        const showDeleted = booleanParam(url, "showDeleted");
        const singleEvents = booleanParam(url, "singleEvents");
        const pageSize = maxResultsParam(url, MAX_RESULTS, DEFAULT_RESULTS);
        if (syncToken !== null) {
          const clash = NOT_WITH_SYNC_TOKEN.find((p) => sp.has(p));
          if (clash) throw invalid(`The ${clash} parameter cannot be used together with syncToken.`);
          if (showDeleted === false) throw invalid("The showDeleted parameter cannot be false together with syncToken.");
          quirky.syncTokenGone(rctx, data.owner(calendar));
        }
        const timeMin = instantParam(url, "timeMin");
        const timeMax = instantParam(url, "timeMax");
        if (timeMin !== undefined && timeMax !== undefined && timeMax <= timeMin) throw timeRangeEmpty();
        const orderBy = sp.get("orderBy");
        if (orderBy !== null && orderBy !== "startTime" && orderBy !== "updated") throw invalidParameter("orderBy", orderBy);
        if (orderBy === "startTime" && singleEvents !== true) {
          throw badRequest("The requested ordering is not available for the particular query.");
        }
        const query: ListQuery = {
          singleEvents: singleEvents === true,
          timeMin: timeMin ?? null,
          timeMax: timeMax ?? null,
          showDeleted: showDeleted === true,
          orderBy: orderBy as ListQuery["orderBy"],
          q: sp.get("q"),
          priv: propertyFilters(url, "privateExtendedProperty"),
          shared: propertyFilters(url, "sharedExtendedProperty"),
        };

        let result;
        try {
          result = data.changes.sync<StoredEvent>({
            collection: calendar.key,
            syncToken,
            pageToken,
            pageSize,
            context: query as unknown as Json,
            list: (c) => {
              const q = (c ?? query) as unknown as ListQuery;
              const pool = q.singleEvents ? data.singleEvents(calendar, q.timeMin ?? -Infinity, q.timeMax ?? Infinity) : data.events(calendar);
              return pool.filter((e) => matches(e, q, data, calendar));
            },
            // Incremental rounds answer every changed event, whatever the
            // first round's window (a superset of what Google may send).
            // Changed instances come back as themselves; a changed series as
            // its master, which `singleEvents=true` would have to expand.
            get: (id) => {
              const e = data.event(calendar, id);
              if (e && isMaster(e) && e.status !== "cancelled" && singleEvents === true) {
                throw unsupported("expanding a changed series in an incremental round with singleEvents=true");
              }
              return e && e.status !== "cancelled" ? e : undefined;
            },
            id: (e) => e.id,
            sortKey: sortKey(query),
          });
        } catch (err) {
          if (err instanceof SyncTokenError) throw fullSyncRequired();
          if (err instanceof PageTokenError) throw invalid("Invalid page token value.");
          throw err;
        }
        const items = result.entries.map((entry) => {
          if (entry.kind === "item") return render(entry.item, data, calendar);
          const gone = data.event(calendar, entry.id);
          return gone ? render(gone, data, calendar) : renderGone(entry.id);
        });
        const events = data.events(calendar);
        const updated = events.reduce((max, e) => Math.max(max, e.updatedMs), 0) || ctx.clock.now();
        const body: Obj = {
          kind: "calendar#events",
          etag: `"p${pad(data.changes.lastSeq(calendar.key), 12)}"`,
          summary: calendar.summary ?? data.calendarId(calendar),
          updated: isoMs(updated),
          timeZone: calendar.timeZone,
          accessRole: role,
          defaultReminders: [],
        };
        if (result.nextPageToken !== null) body.nextPageToken = result.nextPageToken;
        if (result.nextSyncToken !== null) body.nextSyncToken = result.nextSyncToken;
        body.items = items;
        return respond(url, body);
      },
    });

    ctx.route({
      name: "events.insert",
      method: "POST",
      host: HOST,
      path: eventsPath,
      query: ["sendUpdates", "conferenceDataVersion", "fields"],
      handler: async (rctx) => {
        const { request, url, params } = rctx;
        const who = authed(request, WRITE_SCOPES);
        const { calendar } = resolve(who, params.calendarId!, "writer", WRITE_SCOPES);
        checkFields(url);
        const sendUpdates = sendUpdatesParam(url);
        const version = conferenceVersionParam(url);
        const event = insertEvent(calendar, await jsonBody(request), who.account, version, `POST ${HOST}${eventsPath}`);
        quirky.writeRejected(rctx, data.owner(calendar));
        data.put(calendar, event, "create", { sendUpdates, actor: who.account });
        return respond(url, render(event, data, calendar));
      },
    });

    ctx.route({
      name: "events.get",
      method: "GET",
      host: HOST,
      path: eventPath,
      query: ["fields"],
      handler: ({ request, url, params }) => {
        const who = authed(request, READ_SCOPES);
        const { calendar } = resolve(who, params.calendarId!, "reader", READ_SCOPES);
        checkFields(url);
        const event = data.resolve(calendar, params.eventId!);
        if (!event) throw notFound();
        return respond(url, render(event, data, calendar));
      },
    });

    const write = (mode: Exclude<WriteMode, "insert">) => async ({ request, url, params }: RouteContext) => {
      const who = authed(request, WRITE_SCOPES);
      const { calendar } = resolve(who, params.calendarId!, "writer", WRITE_SCOPES);
      checkFields(url);
      const sendUpdates = sendUpdatesParam(url);
      const version = conferenceVersionParam(url);
      const existing = data.resolve(calendar, params.eventId!);
      if (!existing) throw notFound();
      if (existing.status === "cancelled") throw deleted();
      const where = `${request.method} ${HOST}${eventPath}`;
      const fields = eventFields(await jsonBody(request), { mode, where, calendar, conferenceDataVersion: version, existing, ids: ctx.ids }, data);
      // Google re-anchors or drops a series' exceptions and cancelled
      // instances when the series moves; the fake doesn't model which.
      if (isMaster(existing) && seriesShapeChanged(existing, fields) && data.events(calendar).some((e) => e.recurringEventId === existing.id)) {
        throw unsupported(`moving or reshaping a series that has changed or cancelled instances (${where})`);
      }
      const { id: _id, ...rest } = fields;
      const next: StoredEvent = {
        id: existing.id,
        calendarKey: existing.calendarKey,
        creatorRef: existing.creatorRef,
        organizerRef: existing.organizerRef,
        iCalUID: existing.iCalUID,
        sequence: existing.sequence + (significantChange(existing, fields) ? 1 : 0),
        createdMs: existing.createdMs,
        updatedMs: ctx.clock.now(),
        rev: existing.rev,
        ...(existing.recurringEventId !== undefined ? { recurringEventId: existing.recurringEventId, originalStart: existing.originalStart } : {}),
        ...rest,
      };
      // The first write to a computed instance stores it (an exception).
      data.put(calendar, next, data.event(calendar, existing.id) ? "update" : "create", { sendUpdates, actor: who.account });
      return respond(url, render(next, data, calendar));
    };

    ctx.route({
      name: "events.patch",
      method: "PATCH",
      host: HOST,
      path: eventPath,
      query: ["sendUpdates", "conferenceDataVersion", "fields"],
      handler: write("patch"),
    });

    ctx.route({
      name: "events.update",
      method: "PUT",
      host: HOST,
      path: eventPath,
      query: ["sendUpdates", "conferenceDataVersion", "fields"],
      handler: write("update"),
    });

    ctx.route({
      name: "events.delete",
      method: "DELETE",
      host: HOST,
      path: eventPath,
      query: ["sendUpdates"],
      handler: ({ request, url, params }) => {
        const who = authed(request, WRITE_SCOPES);
        const { calendar } = resolve(who, params.calendarId!, "writer", WRITE_SCOPES);
        const sendUpdates = sendUpdatesParam(url);
        const existing = data.resolve(calendar, params.eventId!);
        if (!existing) throw notFound();
        if (existing.status === "cancelled") throw deleted();
        const now = ctx.clock.now();
        const tombstone: StoredEvent = { ...existing, status: "cancelled", updatedMs: now };
        data.put(calendar, tombstone, "delete", { sendUpdates, actor: who.account });
        // Deleting a series cancels its stored instances too.
        if (isMaster(existing)) {
          for (const e of data.events(calendar)) {
            if (e.recurringEventId === existing.id && e.status !== "cancelled") data.put(calendar, { ...e, status: "cancelled", updatedMs: now }, "delete", { sendUpdates, actor: who.account });
          }
        }
        return new Response(null, { status: 204 });
      },
    });

    registerFreeBusy(ctx, data, authed);
    registerCalendarList(ctx, data, authed);
    registerSeed(ctx, data, insertEvent);
  },
});

type Authed = (request: Request, scopes: readonly string[]) => GoogleBearerIdentity;

/** Busy intervals of `calendar` in [min, max): opaque, live, not declined by the owner; clipped and merged. */
function busyIntervals(data: GoogleCalendarData, calendar: CalendarRecord, min: number, max: number): [number, number][] {
  const owner = data.owner(calendar)?.address;
  const spans = data
    .singleEvents(calendar, min, max)
    .filter((e) => e.status !== "cancelled" && e.transparency !== "transparent")
    .filter((e) => !(e.attendees ?? []).some((a) => a.email === owner && a.responseStatus === "declined"))
    .filter((e) => e.end.ms > min && e.start.ms < max)
    .map((e): [number, number] => [Math.max(e.start.ms, min), Math.min(e.end.ms, max)])
    .filter(([s, e]) => e > s)
    .sort((a, b) => a[0] - b[0]);
  const merged: [number, number][] = [];
  for (const span of spans) {
    const last = merged[merged.length - 1];
    if (last && span[0] <= last[1]) last[1] = Math.max(last[1], span[1]);
    else merged.push([...span]);
  }
  return merged;
}

function registerFreeBusy(ctx: ModuleContext, data: GoogleCalendarData, authed: Authed): void {
  const where = `POST ${HOST}${BASE}/freeBusy`;
  ctx.route({
    name: "freeBusy.query",
    method: "POST",
    host: HOST,
    path: `${BASE}/freeBusy`,
    query: ["fields"],
    handler: async ({ request, url }) => {
      const who = authed(request, FREEBUSY_SCOPES);
      checkFields(url);
      const body = await jsonBody(request);
      if (body === null || typeof body !== "object" || Array.isArray(body)) throw badRequest();
      const b = body as Obj;
      assertKnownFields(b, ["timeMin", "timeMax", "items", "timeZone"], where);
      if (b.timeMin === undefined) throw required("Missing timeMin parameter.");
      if (b.timeMax === undefined) throw required("Missing timeMax parameter.");
      const min = typeof b.timeMin === "string" ? parseInstant(b.timeMin) : null;
      const max = typeof b.timeMax === "string" ? parseInstant(b.timeMax) : null;
      if (min === null || max === null) throw badRequest();
      if (max <= min) throw timeRangeEmpty();
      const tz = b.timeZone ?? "UTC";
      if (typeof tz !== "string" || !isTimeZone(tz)) throw invalid("Invalid time zone.");
      const items = b.items ?? [];
      if (!Array.isArray(items)) throw badRequest();
      const calendars: Obj = {};
      for (const item of items) {
        if (item === null || typeof item !== "object" || Array.isArray(item)) throw badRequest();
        assertKnownFields(item, ["id"], `${where} items[]`);
        const id = (item as Obj).id;
        if (typeof id !== "string" || id === "") throw required("Missing calendar id.");
        const calendar = data.findCalendar(id, who.account);
        if (!calendar || !atLeast(data.roleOf(who.account, calendar), "freeBusyReader")) {
          calendars[id] = { errors: [{ domain: "global", reason: "notFound" }], busy: [] };
          continue;
        }
        calendars[id] = {
          busy: busyIntervals(data, calendar, min, max).map(([s, e]) => ({ start: formatDateTime(s, tz), end: formatDateTime(e, tz) })),
        };
      }
      return respond(url, { kind: "calendar#freeBusy", timeMin: isoMs(min), timeMax: isoMs(max), calendars });
    },
  });
}

const ROLES: readonly CalendarRole[] = ["freeBusyReader", "reader", "writer", "owner"];

function registerCalendarList(ctx: ModuleContext, data: GoogleCalendarData, authed: Authed): void {
  const entry = (viewer: Account, calendar: CalendarRecord, role: CalendarRole): Obj => {
    const primary = calendar.id === null && calendar.ownerRef === `${viewer.provider}:${viewer.subject}`;
    const id = data.calendarId(calendar);
    const out: Obj = {
      kind: "calendar#calendarListEntry",
      etag: `"${pad(data.changes.lastSeq(calendar.key), 16)}"`,
      id,
      summary: calendar.summary ?? id,
      timeZone: calendar.timeZone,
      colorId: "14",
      backgroundColor: "#9fe1e7",
      foregroundColor: "#000000",
      selected: true,
      accessRole: role,
      defaultReminders: [],
    };
    if (primary) out.primary = true;
    out.conferenceProperties = { allowedConferenceSolutionTypes: ["hangoutsMeet"] };
    return out;
  };

  /** The viewer's calendar list: their primary, then what later modules listed, with live roles. */
  const listOf = (viewer: Account): { calendar: CalendarRecord; role: CalendarRole }[] => {
    const out = [{ calendar: data.primaryCalendar(viewer), role: "owner" as CalendarRole }];
    for (const key of data.listedCalendars(viewer)) {
      const calendar = data.calendar(key);
      const role = calendar ? data.roleOf(viewer, calendar) : null;
      if (calendar && role !== null && !out.some((o) => o.calendar.key === key)) out.push({ calendar, role });
    }
    return out;
  };

  ctx.route({
    name: "calendarList.list",
    method: "GET",
    host: HOST,
    path: `${BASE}/users/me/calendarList`,
    query: ["minAccessRole", "showHidden", "showDeleted", "maxResults", "pageToken", "fields"],
    handler: ({ request, url }) => {
      const who = authed(request, LIST_SCOPES);
      checkFields(url);
      const minRole = url.searchParams.get("minAccessRole");
      if (minRole !== null && !(ROLES as readonly string[]).includes(minRole)) throw invalidParameter("minAccessRole", minRole);
      booleanParam(url, "showHidden");
      booleanParam(url, "showDeleted");
      const pageSize = maxResultsParam(url, 250, 100);
      const pageToken = url.searchParams.get("pageToken");
      let offset = 0;
      if (pageToken !== null) {
        const p = decodeToken(pageToken);
        if (p === null || typeof p !== "object" || Array.isArray(p) || p.k !== "calendarList" || typeof p.o !== "number") {
          throw invalid("Invalid page token value.");
        }
        offset = p.o;
      }
      const all = listOf(who.account).filter((e) => minRole === null || atLeast(e.role, minRole as CalendarRole));
      const page = all.slice(offset, offset + pageSize);
      const body: Obj = { kind: "calendar#calendarList", etag: `"${pad(all.length, 16)}"` };
      if (offset + pageSize < all.length) body.nextPageToken = encodeToken({ k: "calendarList", o: offset + pageSize });
      body.items = page.map((e) => entry(who.account, e.calendar, e.role));
      return respond(url, body);
    },
  });

  ctx.route({
    name: "calendarList.get",
    method: "GET",
    host: HOST,
    path: `${BASE}/users/me/calendarList/:calendarId`,
    query: ["fields"],
    handler: ({ request, url, params }) => {
      const who = authed(request, LIST_SCOPES);
      checkFields(url);
      const calendar = data.findCalendar(params.calendarId!, who.account);
      const found = calendar && listOf(who.account).find((e) => e.calendar.key === calendar.key);
      if (!found) throw notFound();
      return respond(url, entry(who.account, found.calendar, found.role));
    },
  });
}

type InsertEvent = (calendar: CalendarRecord, body: unknown, creator: Account, version: 0 | 1, where: string) => StoredEvent;

function registerSeed(ctx: ModuleContext, data: GoogleCalendarData, insertEvent: InsertEvent): void {
  const isObj = (v: unknown): v is Obj => v !== null && typeof v === "object" && !Array.isArray(v);
  const account = (address: unknown, where: string): Account => {
    if (typeof address !== "string") throw new Error(`${where}: needs an account address`);
    const found = ctx.directory.findAccount(PROVIDER, address);
    if (!found) throw new Error(`${where}: no Google account ${address}`);
    return found;
  };
  const list = (value: unknown, where: string): unknown[] => {
    if (value === undefined) return [];
    if (!Array.isArray(value)) throw new Error(`${where} must be a list`);
    return value;
  };

  ctx.seedSection("googleCalendar", (value, { afterCommit }) => {
    if (!isObj(value)) throw new Error("googleCalendar must be an object");
    for (const key of Object.keys(value)) if (key !== "calendars" && key !== "events") throw new Error(`googleCalendar: unknown key ${key}`);
    const calendars = list(value.calendars, "googleCalendar.calendars").map((c, i) => {
      const where = `googleCalendar.calendars[${i}]`;
      if (!isObj(c)) throw new Error(`${where} must be an object`);
      for (const key of Object.keys(c)) if (!["account", "timeZone", "summary"].includes(key)) throw new Error(`${where}: unknown key ${key}`);
      const owner = account(c.account, where);
      if (c.timeZone !== undefined && (typeof c.timeZone !== "string" || !isTimeZone(c.timeZone))) {
        throw new Error(`${where}: timeZone must be an IANA zone`);
      }
      if (c.summary !== undefined && c.summary !== null && typeof c.summary !== "string") throw new Error(`${where}: summary must be a string`);
      const cal = data.primaryCalendar(owner, {
        ...(c.timeZone !== undefined ? { timeZone: c.timeZone as string } : {}),
        ...(c.summary !== undefined ? { summary: c.summary as string | null } : {}),
      });
      return { id: data.calendarId(cal), timeZone: cal.timeZone };
    });
    const changes: ReturnType<GoogleCalendarData["put"]>[] = [];
    const events = list(value.events, "googleCalendar.events").map((e, i) => {
      const where = `googleCalendar.events[${i}]`;
      if (!isObj(e)) throw new Error(`${where} must be an object`);
      const { calendar: address, ...body } = e;
      const owner = account(address, where);
      const cal = data.primaryCalendar(owner);
      const event = insertEvent(cal, body, owner, 1, `seed ${where}`);
      changes.push(data.put(cal, event, "create" as ChangeKind, { silent: true }));
      return { calendar: data.calendarId(cal), id: event.id };
    });
    afterCommit(() => {
      for (const change of changes) data.emit(change);
    });
    return { calendars, events };
  });
}

