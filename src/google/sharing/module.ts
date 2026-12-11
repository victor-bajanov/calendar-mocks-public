/**
 * Google Calendar sharing (`www.googleapis.com/calendar/v3`): ACL rules
 * (`calendars/{id}/acl`), calendar-list insert and delete for shared
 * calendars, and what sharing does to everyone else's access. Mount it after
 * `google.oauth` and `google.calendar`; it builds on the Calendar module's
 * shared data (`googleCalendarData`) without changing that module:
 *
 * - An access rule hands the Calendar module each grantee's role, so events,
 *   `freeBusy` and the calendar list follow the ACL.
 * - An interceptor on the Calendar module's reads hides others' private
 *   events from `reader` and `writerWithoutPrivateAccess` grantees, shows
 *   `writerWithoutPrivateAccess` where that module only knows `writer`, and
 *   refuses such a grantee's change to a private event it didn't create.
 *
 * Seed section `googleSharing`:
 * `{acl: [{calendar, scope: {type, value?}, role}], calendarList: [{account, calendar}]}`,
 * where `calendar` is the owner's address.
 */

import { assertKnownFields, FakeUnimplementedError, json } from "../../core/errors.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { quirks, type Quirks } from "../../shared/quirks.ts";
import { decodeToken, encodeToken } from "../../shared/tokens.ts";
import { googleCalendarData, type CalendarRecord, type GoogleCalendarData, type StoredEvent } from "../calendar/index.ts";
import { applyFields, parseFields, type Selection } from "../calendar/fields.ts";
import { apiError, badRequest, duplicate, invalid, invalidFields, invalidParameter, notFound, required, writerAccessRequired } from "../calendar/wire.ts";
import { googleBearer, type GoogleBearerIdentity } from "../oauth/bearer.ts";
import {
  calendarRole,
  createAclStore,
  grantsMore,
  isAclRole,
  ruleId,
  seesPrivate,
  SCOPE_TYPES,
  type AclRole,
  type AclStore,
  type Delay,
  type ScopeType,
  type StoredRule,
} from "./acl.ts";

export const HOST = "www.googleapis.com";
const BASE = "/calendar/v3";
const PROVIDER = "google";
/** The Calendar module these hooks attach to. */
const CALENDAR_MODULE = "google.calendar";
export const PROPAGATION_QUIRK = "sharing_propagation_delay";
export const REVOCATION_QUIRK = "revocation_lag";
type DelayParams = Delay & { [k: string]: number };

const S = "https://www.googleapis.com/auth/";
const OWNED = `${S}calendar.events.owned`;
const ACL_READ_SCOPES = [`${S}calendar`, `${S}calendar.acls`, `${S}calendar.acls.readonly`];
const ACL_WRITE_SCOPES = [`${S}calendar`, `${S}calendar.acls`];
const LIST_WRITE_SCOPES = [`${S}calendar`, `${S}calendar.calendarlist`];
// The Calendar module's own scope sets, for telling whether its handler will serve a request.
const EVENT_READ_SCOPES = [`${S}calendar`, `${S}calendar.readonly`, `${S}calendar.events`, `${S}calendar.events.readonly`, OWNED];
const EVENT_WRITE_SCOPES = [`${S}calendar`, `${S}calendar.events`, OWNED];
const LIST_READ_SCOPES = [`${S}calendar`, `${S}calendar.readonly`, `${S}calendar.calendarlist`, `${S}calendar.calendarlist.readonly`];

const ACL_PAGE_DEFAULT = 100;
const ACL_PAGE_MAX = 250;
const ADDRESS = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;
const DOMAIN = /^[a-z0-9-]+(\.[a-z0-9-]+)+$/;
/**
 * What a grantee without private access still sees of someone else's private
 * event. `visibility` stays: Google keeps it on the redacted event, and it is
 * how a client tells the event is private and shows it as "Busy" (observed
 * live against Google with a writerWithoutPrivateAccess viewer).
 */
const HIDDEN_EVENT_KEEPS = [
  "kind", "etag", "id", "status", "htmlLink", "created", "updated", "start", "end", "transparency", "visibility", "iCalUID", "sequence", "eventType",
];

type Obj = Record<string, unknown>;

const ownerAccessRequired = () => apiError(403, "requiredAccessLevel", "You need to have owner access to this calendar.", {}, "calendar");
const cannotChangeOwnAcl = () => apiError(403, "cannotChangeOwnAcl", "Cannot change your own access level.");
const cannotRemovePrimary = () => apiError(403, "forbidden", "Forbidden");

const pad = (n: number, width: number): string => String(n).padStart(width, "0");
const isObj = (v: unknown): v is Obj => v !== null && typeof v === "object" && !Array.isArray(v);
const isPrivate = (e: StoredEvent): boolean => e.visibility === "private" || e.visibility === "confidential";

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

function selection(url: URL): Selection | null {
  const fields = url.searchParams.get("fields");
  if (fields === null || fields === "") return null;
  try {
    return parseFields(fields);
  } catch {
    throw invalidFields(fields);
  }
}

function respond(body: Obj, fields: Selection | null): Response {
  return json(fields ? applyFields(body, fields) : body);
}

/** A rule's scope from a request body or seed (normalised), or the Google error. */
function parseScope(raw: unknown, where: string): { type: ScopeType; value: string | null } {
  if (raw === undefined) throw required("Missing scope.");
  if (!isObj(raw)) throw badRequest();
  assertKnownFields(raw, ["type", "value"], `${where} scope`);
  const type = raw.type;
  if (type === "group") throw new FakeUnimplementedError({ what: `ACL scope type "group" on ${where}` });
  if (typeof type !== "string" || !(SCOPE_TYPES as readonly string[]).includes(type)) throw invalid("Invalid scope type.");
  if (type === "default") {
    if (raw.value !== undefined) throw invalid("The default scope takes no value.");
    return { type, value: null };
  }
  if (typeof raw.value !== "string" || raw.value === "") throw required("Missing scope value.");
  const value = raw.value.trim().toLowerCase();
  if (!(type === "user" ? ADDRESS : DOMAIN).test(value)) throw invalid(`Invalid scope value: ${raw.value}`);
  return { type: type as ScopeType, value };
}

function parseRole(raw: unknown): AclRole {
  if (raw === undefined) throw required("Missing role.");
  if (!isAclRole(raw)) throw invalid("Invalid role.");
  return raw;
}

/** The ACL rule body a write sends: read-only fields a client sends back are ignored. */
function ruleBody(raw: unknown, where: string): Obj {
  if (!isObj(raw)) throw badRequest();
  assertKnownFields(raw, ["role", "scope", "kind", "etag", "id"], where);
  return raw;
}

function renderRule(rule: Pick<StoredRule, "id" | "type" | "value" | "role" | "rev">): Obj {
  const scope: Obj = { type: rule.type };
  if (rule.value !== null) scope.value = rule.value;
  return { kind: "calendar#aclRule", etag: `"${pad(rule.rev, 8)}"`, id: rule.id, scope, role: rule.role };
}

function propagationParams(raw: unknown): Delay {
  if (!isObj(raw) || Object.keys(raw).some((k) => k !== "ms" && k !== "calls")) throw new Error("params are {ms?, calls?}");
  const out: Delay = {};
  if (raw.ms !== undefined) {
    if (typeof raw.ms !== "number" || !Number.isInteger(raw.ms) || raw.ms < 0) throw new Error("ms must be a non-negative integer");
    out.ms = raw.ms;
  }
  if (raw.calls !== undefined) {
    if (typeof raw.calls !== "number" || !Number.isInteger(raw.calls) || raw.calls < 1) throw new Error("calls must be a positive integer");
    out.calls = raw.calls;
  }
  if (out.ms === undefined && out.calls === undefined) throw new Error("give ms, calls or both");
  return out;
}

export const googleSharing = defineModule({
  name: "google.sharing",
  setup(ctx) {
    const data = googleCalendarData(ctx);
    const bearer = googleBearer(ctx);
    // Lagged deletions settle inside access checks; `prune` is defined below.
    const acl = createAclStore(ctx, {
      onRemoved: (key) => {
        const calendar = data.calendar(key);
        if (calendar) prune(calendar);
      },
    });
    const q = quirks(ctx);

    q.define<DelayParams>({
      name: PROPAGATION_QUIRK,
      description:
        "a new rule, or a role raised, reaches the grantee (events, free/busy, calendar list) only after {ms} of fake time " +
        "and/or {calls} access checks; until then the previous role applies. The ACL API shows the change at once. " +
        "Scoped by the account that changes the ACL",
      cites:
        "Google Calendar Help, 'Share your calendar with someone' (sharing changes can take a while to show); " +
        "a live capture where the grantee's events read answered 404 notFound for seconds after acl.insert answered 200",
      params: (raw) => propagationParams(raw) as DelayParams,
    });
    q.define<DelayParams>({
      name: REVOCATION_QUIRK,
      description:
        "a deleted rule, or a role lowered, keeps giving the grantee its previous role for {ms} of fake time and/or " +
        "{calls} access checks. The ACL API shows the change at once (a deleted rule is gone from it). " +
        "Scoped by the account that changes the ACL",
      cites:
        "Google Calendar Help, 'Share your calendar with someone' (changes to sharing can take some time to apply); " +
        "live delegated-access runs that have to wait for an un-share or a role change to show in the grantee's reads",
      params: (raw) => propagationParams(raw) as DelayParams,
    });

    data.addAccessRule((viewer, calendar) => calendarRole(acl.roleOf(viewer, calendar, true)));

    /** Drops the calendar from the lists of accounts that can no longer see it. */
    const prune = (calendar: CalendarRecord): void => {
      for (const account of ctx.directory.accounts()) {
        if (account.provider !== PROVIDER) continue;
        const listed = data.listedCalendars(account);
        if (listed.includes(calendar.key) && acl.roleOf(account, calendar, false) === "none") {
          data.setListedCalendars(
            account,
            listed.filter((k) => k !== calendar.key),
          );
        }
      }
    };

    registerAcl(ctx, data, acl, bearer, q, prune);
    registerCalendarList(ctx, data, acl, bearer);
    registerCalendarHooks(ctx, data, acl, bearer);
    registerSeed(ctx, data, acl);
  },
});

type Bearer = ReturnType<typeof googleBearer>;

/** The owner's own rule, which Google lists but nobody can change. */
function ownerRule(data: GoogleCalendarData, calendar: CalendarRecord): StoredRule | null {
  const owner = data.owner(calendar);
  return owner ? { id: ruleId("user", owner.address), type: "user", value: owner.address, role: "owner", rev: 0 } : null;
}

function registerAcl(ctx: ModuleContext, data: GoogleCalendarData, acl: AclStore, bearer: Bearer, q: Quirks, prune: (c: CalendarRecord) => void): void {
  const aclPath = `${BASE}/calendars/:calendarId/acl`;
  const rulePath = `${aclPath}/:ruleId`;

  /** The calendar, if the caller may manage its sharing: no access is 404, less than owner 403. */
  const managed = (who: GoogleBearerIdentity, calendarId: string): CalendarRecord => {
    const calendar = data.findCalendar(calendarId, who.account);
    const role = calendar ? data.roleOf(who.account, calendar) : null;
    if (!calendar || role === null || role === "freeBusyReader") throw notFound();
    if (role !== "owner") throw ownerAccessRequired();
    return calendar;
  };

  const isOwnerRule = (calendar: CalendarRecord, id: string): boolean => id === ownerRule(data, calendar)?.id;

  const normaliseId = (raw: string): string => {
    const at = raw.indexOf(":");
    return at < 0 ? raw : `${raw.slice(0, at)}:${raw.slice(at + 1).toLowerCase()}`;
  };

  /** The active delay quirk's params for this change, spending one use. */
  const delayFor = (quirk: string, who: GoogleBearerIdentity, rctx: RouteContext): Delay | undefined =>
    q.check<DelayParams>(quirk, { account: who.account, route: `${rctx.module}/${rctx.route}`, caller: rctx.caller });

  ctx.route({
    name: "acl.list",
    method: "GET",
    host: HOST,
    path: aclPath,
    query: ["maxResults", "pageToken", "fields"],
    handler: ({ request, url, params }) => {
      const who = bearer(request, { anyOf: ACL_READ_SCOPES });
      const calendar = managed(who, params.calendarId!);
      const fields = selection(url);
      const max = url.searchParams.get("maxResults");
      if (max !== null && (!/^\d+$/.test(max) || Number(max) < 1)) {
        throw invalid(`Invalid value '${max}'. Values must be within the range: [1, ${ACL_PAGE_MAX}]`);
      }
      const size = max === null ? ACL_PAGE_DEFAULT : Math.min(Number(max), ACL_PAGE_MAX);
      let offset = 0;
      const token = url.searchParams.get("pageToken");
      if (token !== null) {
        const p = decodeToken(token);
        if (!isObj(p) || p.k !== "acl" || p.c !== calendar.key || typeof p.o !== "number") throw invalid("Invalid page token value.");
        offset = p.o;
      }
      const own = ownerRule(data, calendar);
      const all = [...(own ? [own] : []), ...acl.rules(calendar)];
      const body: Obj = { kind: "calendar#acl", etag: `"${pad(acl.rev(), 8)}"` };
      if (offset + size < all.length) body.nextPageToken = encodeToken({ k: "acl", c: calendar.key, o: offset + size });
      body.items = all.slice(offset, offset + size).map(renderRule);
      return respond(body, fields);
    },
  });

  ctx.route({
    name: "acl.get",
    method: "GET",
    host: HOST,
    path: rulePath,
    query: ["fields"],
    handler: ({ request, url, params }) => {
      const who = bearer(request, { anyOf: ACL_READ_SCOPES });
      const calendar = managed(who, params.calendarId!);
      const fields = selection(url);
      const id = normaliseId(params.ruleId!);
      const rule = isOwnerRule(calendar, id) ? ownerRule(data, calendar) : acl.rule(calendar, id);
      if (!rule) throw notFound();
      return respond(renderRule(rule), fields);
    },
  });

  ctx.route({
    name: "acl.insert",
    method: "POST",
    host: HOST,
    path: aclPath,
    query: ["sendNotifications", "fields"],
    handler: async (rctx) => {
      const { request, url, params } = rctx;
      const who = bearer(request, { anyOf: ACL_WRITE_SCOPES });
      const calendar = managed(who, params.calendarId!);
      const fields = selection(url);
      booleanParam(url, "sendNotifications");
      const where = `POST ${HOST}${aclPath}`;
      const body = ruleBody(await jsonBody(request), where);
      const scope = parseScope(body.scope, where);
      const role = parseRole(body.role);
      const id = ruleId(scope.type, scope.value);
      if (isOwnerRule(calendar, id)) throw cannotChangeOwnAcl();
      if (acl.rule(calendar, id)) throw duplicate();
      const rule = acl.insert(calendar, scope.type, scope.value, role, delayFor(PROPAGATION_QUIRK, who, rctx));
      prune(calendar);
      return respond(renderRule(rule), fields);
    },
  });

  const change = (mode: "update" | "patch") => async (rctx: RouteContext) => {
    const { request, url, params } = rctx;
    const who = bearer(request, { anyOf: ACL_WRITE_SCOPES });
    const calendar = managed(who, params.calendarId!);
    const fields = selection(url);
    booleanParam(url, "sendNotifications");
    const id = normaliseId(params.ruleId!);
    if (isOwnerRule(calendar, id)) throw cannotChangeOwnAcl();
    const where = `${request.method} ${HOST}${rulePath}`;
    const body = ruleBody(await jsonBody(request), where);
    const rule = acl.rule(calendar, id);
    if (!rule) throw notFound();
    if (body.scope !== undefined) {
      const scope = parseScope(body.scope, where);
      if (ruleId(scope.type, scope.value) !== rule.id) throw invalid("The scope of a rule can't be changed.");
    }
    if (mode === "update" || body.role !== undefined) {
      const role = parseRole(body.role);
      // Raising a role propagates late, lowering it is revoked late; the same role changes nothing.
      if (role !== rule.role) {
        const quirk = grantsMore(role, rule.role) ? PROPAGATION_QUIRK : REVOCATION_QUIRK;
        acl.setRole(calendar, rule, role, delayFor(quirk, who, rctx));
      }
    }
    prune(calendar);
    return respond(renderRule(rule), fields);
  };

  for (const [name, method, mode] of [
    ["acl.update", "PUT", "update"],
    ["acl.patch", "PATCH", "patch"],
  ] as const) {
    ctx.route({ name, method, host: HOST, path: rulePath, query: ["sendNotifications", "fields"], handler: change(mode) });
  }

  ctx.route({
    name: "acl.delete",
    method: "DELETE",
    host: HOST,
    path: rulePath,
    handler: (rctx) => {
      const { request, params } = rctx;
      const who = bearer(request, { anyOf: ACL_WRITE_SCOPES });
      const calendar = managed(who, params.calendarId!);
      const id = normaliseId(params.ruleId!);
      if (isOwnerRule(calendar, id)) throw cannotChangeOwnAcl();
      if (!acl.rule(calendar, id)) throw notFound();
      acl.remove(calendar, id, delayFor(REVOCATION_QUIRK, who, rctx));
      prune(calendar);
      return new Response(null, { status: 204 });
    },
  });
}

/** The wire role: the Calendar module's, sharpened to `writerWithoutPrivateAccess` where the ACL says so. */
function wireRole(acl: AclStore, viewer: Account, calendar: CalendarRecord, calendarModuleRole: string): string {
  const sharpened = calendarModuleRole === "writer" && acl.roleOf(viewer, calendar, false) === "writerWithoutPrivateAccess";
  return sharpened ? "writerWithoutPrivateAccess" : calendarModuleRole;
}

function registerCalendarList(ctx: ModuleContext, data: GoogleCalendarData, acl: AclStore, bearer: Bearer): void {
  const listPath = `${BASE}/users/me/calendarList`;

  /** The Calendar module's calendar-list entry shape (its `calendarList.get` answers the same). */
  const entry = (viewer: Account, calendar: CalendarRecord, role: string): Obj => {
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
    if (calendar.id === null && calendar.ownerRef === accountRef(viewer)) out.primary = true;
    out.conferenceProperties = { allowedConferenceSolutionTypes: ["hangoutsMeet"] };
    return out;
  };

  ctx.route({
    name: "calendarList.insert",
    method: "POST",
    host: HOST,
    path: listPath,
    query: ["fields"],
    handler: async ({ request, url }) => {
      const who = bearer(request, { anyOf: LIST_WRITE_SCOPES });
      const fields = selection(url);
      const body = await jsonBody(request);
      if (!isObj(body)) throw badRequest();
      assertKnownFields(body, ["id", "kind", "etag"], `POST ${HOST}${listPath}`);
      if (typeof body.id !== "string" || body.id === "") throw required("Missing calendar id.");
      const calendar = data.findCalendar(body.id, who.account);
      const role = calendar ? data.roleOf(who.account, calendar) : null;
      if (!calendar || role === null) throw notFound();
      const own = calendar.ownerRef === accountRef(who.account) && calendar.id === null;
      const listed = data.listedCalendars(who.account);
      if (!own && !listed.includes(calendar.key)) data.setListedCalendars(who.account, [...listed, calendar.key]);
      return respond(entry(who.account, calendar, wireRole(acl, who.account, calendar, role)), fields);
    },
  });

  ctx.route({
    name: "calendarList.delete",
    method: "DELETE",
    host: HOST,
    path: `${listPath}/:calendarId`,
    handler: ({ request, params }) => {
      const who = bearer(request, { anyOf: LIST_WRITE_SCOPES });
      const calendar = data.findCalendar(params.calendarId!, who.account);
      if (calendar && calendar.id === null && calendar.ownerRef === accountRef(who.account)) throw cannotRemovePrimary();
      const listed = data.listedCalendars(who.account);
      if (!calendar || !listed.includes(calendar.key) || data.roleOf(who.account, calendar) === null) throw notFound();
      data.setListedCalendars(
        who.account,
        listed.filter((k) => k !== calendar.key),
      );
      return new Response(null, { status: 204 });
    },
  });
}

/**
 * Hooks on the Calendar module's routes (an interceptor, so that module
 * stays unaware of sharing): private events hidden from grantees without
 * private access, `writerWithoutPrivateAccess` shown where that module says
 * `writer`, and such a grantee's change to a private event refused.
 */
/**
 * True when an events list matches on content (`q`, extended properties),
 * in this request or, for a later page, in the full round its page token
 * carries (the shared change log's tokens keep the round's query as `x`,
 * and `f` is null for a full round; incremental rounds aren't filtered).
 */
function contentFiltered(url: URL): boolean {
  const sp = url.searchParams;
  if (sp.has("q") || sp.has("privateExtendedProperty") || sp.has("sharedExtendedProperty")) return true;
  const pageToken = sp.get("pageToken");
  if (pageToken === null) return false;
  const p = decodeToken(pageToken);
  if (!isObj(p) || p.k !== "page" || p.f !== null || !isObj(p.x)) return false;
  const nonEmpty = (v: unknown): boolean => Array.isArray(v) && v.length > 0;
  return typeof p.x.q === "string" || nonEmpty(p.x.priv) || nonEmpty(p.x.shared);
}

function registerCalendarHooks(ctx: ModuleContext, data: GoogleCalendarData, acl: AclStore, bearer: Bearer): void {
  /** The caller, when the Calendar module will serve them on another's calendar; else undefined (it answers alone). */
  const viewerOf = (request: Request, scopes: readonly string[]): Account | undefined => {
    let who: GoogleBearerIdentity;
    try {
      who = bearer(request, { anyOf: scopes });
    } catch {
      return undefined;
    }
    // An events.owned-only token never reaches someone else's calendar.
    if (scopes.filter((s) => who.scopes.includes(s)).every((s) => s === OWNED)) return undefined;
    return who.account;
  };

  /**
   * Runs the handler with `fields` held back, rewrites its 200 answer, then
   * applies `fields`. A `fields` value that doesn't parse goes through
   * untouched, so the handler answers it in its own order.
   */
  const rewrite = async (rctx: RouteContext, next: () => Promise<Response>, transform: (body: Obj) => Obj): Promise<Response> => {
    const raw = rctx.url.searchParams.get("fields");
    let fields: Selection | null = null;
    if (raw !== null && raw !== "") {
      try {
        fields = parseFields(raw);
      } catch {
        return next();
      }
    }
    const search = rctx.url.search;
    rctx.url.searchParams.delete("fields");
    let res: Response;
    try {
      res = await next();
    } finally {
      rctx.url.search = search;
    }
    if (res.status !== 200) return res;
    return respond(transform((await res.json()) as Obj), fields);
  };

  /** True when `item` is someone else's private event the viewer may see as busy time only. */
  const hidden = (viewer: Account, calendar: CalendarRecord, item: unknown): boolean => {
    if (!isObj(item) || typeof item.id !== "string") return false;
    // `resolve`: a recurring series' computed instances are private when their master is.
    const stored = data.resolve(calendar, item.id);
    return stored !== undefined && isPrivate(stored) && stored.creatorRef !== accountRef(viewer);
  };

  const hide = (viewer: Account, calendar: CalendarRecord, item: unknown): unknown =>
    hidden(viewer, calendar, item) ? Object.fromEntries(Object.entries(item as Obj).filter(([k]) => HIDDEN_EVENT_KEEPS.includes(k))) : item;

  const readEvents = (rctx: RouteContext, next: () => Promise<Response>): Promise<Response> => {
    const viewer = viewerOf(rctx.request, EVENT_READ_SCOPES);
    const calendar = viewer && data.findCalendar(rctx.params.calendarId!, viewer);
    if (!viewer || !calendar) return next();
    const role = acl.roleOf(viewer, calendar, false);
    if (seesPrivate(role) || role === "none" || role === "freeBusyReader") return next();
    // The Calendar module matched content filters against the full event; a
    // hidden event that matched would tell the viewer it exists, so drop it.
    const filtered = rctx.route === "events.list" && contentFiltered(rctx.url);
    return rewrite(rctx, next, (body) => {
      if (rctx.route === "events.get") return hide(viewer, calendar, body) as Obj;
      if (body.accessRole === "writer") body.accessRole = role;
      if (Array.isArray(body.items)) {
        const items = filtered ? body.items.filter((item) => !hidden(viewer, calendar, item)) : body.items;
        body.items = items.map((item) => hide(viewer, calendar, item));
      }
      return body;
    });
  };

  const guardPrivateWrite = (rctx: RouteContext): void => {
    const viewer = viewerOf(rctx.request, EVENT_WRITE_SCOPES);
    const calendar = viewer && data.findCalendar(rctx.params.calendarId!, viewer);
    if (!viewer || !calendar || acl.roleOf(viewer, calendar, false) !== "writerWithoutPrivateAccess") return;
    const stored = data.resolve(calendar, rctx.params.eventId!);
    if (stored && stored.status !== "cancelled" && isPrivate(stored) && stored.creatorRef !== accountRef(viewer)) throw writerAccessRequired();
  };

  const readList = (rctx: RouteContext, next: () => Promise<Response>): Promise<Response> => {
    const viewer = viewerOf(rctx.request, LIST_READ_SCOPES);
    if (!viewer) return next();
    const sharpened = new Set(
      data
        .listedCalendars(viewer)
        .map((key) => data.calendar(key))
        .filter((c): c is CalendarRecord => c !== undefined && acl.roleOf(viewer, c, false) === "writerWithoutPrivateAccess")
        .map((c) => data.calendarId(c)),
    );
    if (sharpened.size === 0) return next();
    const sharpen = (e: unknown): void => {
      if (isObj(e) && typeof e.id === "string" && sharpened.has(e.id) && e.accessRole === "writer") e.accessRole = "writerWithoutPrivateAccess";
    };
    return rewrite(rctx, next, (body) => {
      if (rctx.route === "calendarList.get") sharpen(body);
      else if (Array.isArray(body.items)) body.items.forEach(sharpen);
      return body;
    });
  };

  ctx.intercept(async (rctx, next) => {
    if (rctx.module !== CALENDAR_MODULE) return next();
    switch (rctx.route) {
      case "events.list":
      case "events.get":
        return readEvents(rctx, next);
      case "events.patch":
      case "events.update":
      case "events.delete":
        guardPrivateWrite(rctx);
        return next();
      case "calendarList.list":
      case "calendarList.get":
        return readList(rctx, next);
      default:
        return next();
    }
  });
}

function registerSeed(ctx: ModuleContext, data: GoogleCalendarData, acl: AclStore): void {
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
  /** Turns a Google API error thrown by a shared parser into a seed error. */
  const seedError = (where: string, fn: () => void): void => {
    try {
      fn();
    } catch (err) {
      const body = (err as { body?: { error?: { message?: string } } }).body;
      throw new Error(`${where}: ${body?.error?.message ?? (err instanceof Error ? err.message : String(err))}`);
    }
  };

  ctx.seedSection("googleSharing", (value) => {
    if (!isObj(value)) throw new Error("googleSharing must be an object");
    for (const key of Object.keys(value)) if (key !== "acl" && key !== "calendarList") throw new Error(`googleSharing: unknown key ${key}`);
    const rules = list(value.acl, "googleSharing.acl").map((r, i) => {
      const where = `googleSharing.acl[${i}]`;
      if (!isObj(r)) throw new Error(`${where} must be an object`);
      for (const key of Object.keys(r)) if (!["calendar", "scope", "role"].includes(key)) throw new Error(`${where}: unknown key ${key}`);
      const calendar = data.primaryCalendar(account(r.calendar, where));
      let scope!: { type: ScopeType; value: string | null };
      let role!: AclRole;
      seedError(where, () => {
        scope = parseScope(r.scope, where);
        role = parseRole(r.role);
      });
      const id = ruleId(scope.type, scope.value);
      if (id === ownerRule(data, calendar)?.id) throw new Error(`${where}: the owner's own rule can't be seeded`);
      if (acl.rule(calendar, id)) throw new Error(`${where}: duplicate rule ${id}`);
      acl.insert(calendar, scope.type, scope.value, role);
      return { calendar: data.calendarId(calendar), id, role };
    });
    const entries = list(value.calendarList, "googleSharing.calendarList").map((e, i) => {
      const where = `googleSharing.calendarList[${i}]`;
      if (!isObj(e)) throw new Error(`${where} must be an object`);
      for (const key of Object.keys(e)) if (key !== "account" && key !== "calendar") throw new Error(`${where}: unknown key ${key}`);
      const viewer = account(e.account, where);
      const calendar = data.primaryCalendar(account(e.calendar, where));
      if (acl.roleOf(viewer, calendar, false) === "none") throw new Error(`${where}: ${viewer.address} has no access to ${data.calendarId(calendar)}`);
      const listed = data.listedCalendars(viewer);
      if (calendar.ownerRef !== accountRef(viewer) && !listed.includes(calendar.key)) data.setListedCalendars(viewer, [...listed, calendar.key]);
      return { account: viewer.address, calendar: data.calendarId(calendar) };
    });
    return { acl: rules, calendarList: entries };
  });
}
