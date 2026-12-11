/**
 * Microsoft Graph calendar (`graph-calendar`): events of a mailbox's
 * default calendar on `graph.microsoft.com/v1.0`, under `/me` and
 * `/users/{id | userPrincipalName}`.
 *
 * - `GET calendarView` (window, `$select`, `$top`, `$skip`, `$orderby`,
 *   `$filter`, `$expand`), paged by `@odata.nextLink`.
 * - `GET calendarView/delta`: a round over the first call's window,
 *   `@odata.nextLink` (`$skiptoken`) pages, `@odata.deltaLink`
 *   (`$deltatoken`) at the end, `@removed` for deletions and events that
 *   left the window; a token it can't serve is a 410.
 * - `GET/POST events`, `GET/PATCH/DELETE events/{id}`.
 * - Recurring events: series masters, their occurrences and exceptions
 *   (recurrence.ts); views and delta show occurrences, never masters.
 *
 * Every route needs a Graph bearer from the Entra module and the calendar
 * scopes Graph asks for; `/users/{other}` needs a `.Shared` scope and an
 * access rule granting it (none by default; sharing is a later module).
 * `Prefer`: `IdType`, `outlook.timezone` (UTC), `odata.maxpagesize`,
 * `outlook.body-content-type`. Seed section `graphCalendar`.
 *
 * Quirks `sync_token_gone`, `throttle`, `calendar_write_rejected` and
 * `msa_no_teams`: see quirks.ts.
 */

import { FakeHttpError, FakeUnimplementedError } from "../../core/errors.ts";
import { defineModule, type FakeModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { PageTokenError, SyncTokenError } from "../../shared/changelog.ts";
import { quirks } from "../../shared/quirks.ts";
import { decodeToken, encodeToken } from "../../shared/tokens.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { authenticateGraphRequest, graphError, requireGraphScope, type GraphPrincipal } from "../entra/graph-auth.ts";
import { identityOf } from "../entra/identity.ts";
import { renderEvent, type StoredEvent } from "./event.ts";
import { parseOccurrenceId } from "./recurrence.ts";
import { parseCount, parseExpand, parseFilter, parseOrderBy, parseSelect } from "./query.ts";
import { defineGraphCalendarQuirks } from "./quirks.ts";
import { graphCalendars, type AccessNeed } from "./store.ts";
import { buildUrl, GRAPH_HOST, GRAPH_ROOT, GraphInputError, IMMUTABLE_ID_PREFIX, odata, parseGraphDateTime, parsePrefer, isEventIdShape, REST_ID_PREFIX, type Prefs } from "./wire.ts";

const READ_OWN = ["Calendars.ReadBasic", "Calendars.Read", "Calendars.ReadWrite", "Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];
const WRITE_OWN = ["Calendars.ReadWrite", "Calendars.ReadWrite.Shared"];
const READ_OTHER = ["Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];
const WRITE_OTHER = ["Calendars.ReadWrite.Shared"];

/** Graph's default page size for event collections. */
const DEFAULT_PAGE = 10;
/** Outlook's largest `$top`. */
const MAX_TOP = 1000;

const LIST_QUERY = ["$select", "$top", "$skip", "$orderby", "$filter", "$expand"];

const ROOTS = [
  { prefix: "/v1.0/me", tag: "me" },
  { prefix: "/v1.0/users/:user", tag: "users" },
] as const;

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

/** A delta round's query, carried in its tokens. */
interface DeltaContext {
  startMs: number;
  endMs: number;
  expand: string | null;
}

/** The REST form of an immutable id (same body, other prefix). */
function restFormOf(id: string): string {
  return id.startsWith(IMMUTABLE_ID_PREFIX) ? `${REST_ID_PREFIX}${id.slice(IMMUTABLE_ID_PREFIX.length)}` : id;
}

function deltaContext(c: unknown): DeltaContext {
  if (isObj(c) && typeof c.startMs === "number" && typeof c.endMs === "number") {
    return { startMs: c.startMs, endMs: c.endMs, expand: typeof c.expand === "string" ? c.expand : null };
  }
  return { startMs: 0, endMs: 0, expand: null };
}

/** One of our wrapped delta or skip tokens, or undefined. */
function unwrap(token: string): { t: string; [k: string]: unknown } | undefined {
  const v = decodeToken(token);
  return isObj(v) && typeof v.t === "string" ? (v as { t: string }) : undefined;
}

export function createGraphCalendarModule(): FakeModule {
  return defineModule({
    name: "graph-calendar",
    setup(ctx) {
      const store = graphCalendars(ctx);
      const quirky = defineGraphCalendarQuirks(ctx, quirks(ctx));
      const fail = (rctx: RouteContext, status: number, code: string, message: string) => graphError(ctx, rctx.request, status, code, message);

      /** Runs a handler, turning a `GraphInputError` into Graph's error body. */
      const handle =
        (fn: (rctx: RouteContext) => Response | Promise<Response>) =>
        async (rctx: RouteContext): Promise<Response> => {
          try {
            return await fn(rctx);
          } catch (err) {
            if (err instanceof GraphInputError) throw fail(rctx, err.status, err.code, err.message);
            throw err;
          }
        };

      /** The account `/users/{user}` names, as the principal may see it. */
      const resolveUser = (rctx: RouteContext, principal: GraphPrincipal, raw: string): Account => {
        const dir = ctx.directory;
        const key = raw.trim();
        const account =
          dir.findBySubject(MICROSOFT_PROVIDER, key) ??
          dir.findBySubject(MICROSOFT_PROVIDER, key.toLowerCase()) ??
          (key.includes("@") ? dir.findAccount(MICROSOFT_PROVIDER, key) : undefined);
        if (account === undefined || (accountRef(account) !== accountRef(principal.account) && identityOf(dir, account).tid !== principal.tenantId)) {
          throw fail(rctx, 404, "ErrorInvalidUser", `The requested user '${raw}' is invalid.`);
        }
        return account;
      };

      /** Authenticates, resolves the mailbox, and checks scopes and access. */
      const mailbox = (rctx: RouteContext, need: AccessNeed): { principal: GraphPrincipal; owner: Account } => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        const user = rctx.params.user;
        const owner = user === undefined ? principal.account : resolveUser(rctx, principal, user);
        const own = accountRef(owner) === accountRef(principal.account);
        requireGraphScope(ctx, rctx.request, principal, own ? (need === "read" ? READ_OWN : WRITE_OWN) : need === "read" ? READ_OTHER : WRITE_OTHER);
        if (!store.canAccess(principal.account, owner, need)) {
          throw fail(rctx, 403, "ErrorAccessDenied", "Access is denied. Check credentials and try again.");
        }
        return { principal, owner };
      };

      const goneState = (rctx: RouteContext) =>
        fail(rctx, 410, "SyncStateNotFound", "The sync state generation is not found. Please re-initialize sync.");

      const personal = (owner: Account) => identityOf(ctx.directory, owner).msa;

      const contextUrl = (owner: Account, tail: string) => `${GRAPH_ROOT}/$metadata#users('${owner.subject}')/${tail}`;

      const findEvent = (rctx: RouteContext, owner: Account): StoredEvent => {
        const id = rctx.params.id!;
        if (!isEventIdShape(id)) throw fail(rctx, 400, "ErrorInvalidIdMalformed", "Id is malformed.");
        const ev = store.get(owner, id);
        if (!ev) throw fail(rctx, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return ev;
      };

      const readJson = async (rctx: RouteContext): Promise<unknown> => {
        const text = await rctx.request.text();
        try {
          return JSON.parse(text) as unknown;
        } catch {
          throw new GraphInputError("BadRequest", "Unable to read JSON request payload. Please ensure Content-Type header is set and payload is of valid JSON format.");
        }
      };

      /** One page of a list (calendarView, events), with its nextLink. */
      const listPage = (rctx: RouteContext, principal: GraphPrincipal, owner: Account, prefs: Prefs, raw: StoredEvent[], defaultOrder: (a: StoredEvent, b: StoredEvent) => number, tail: string) => {
        const q = rctx.url.searchParams;
        const select = parseSelect(q.get("$select"));
        const expand = parseExpand(q.get("$expand"));
        const filter = parseFilter(q.get("$filter"));
        const order = parseOrderBy(q.get("$orderby"));
        const top = parseCount(q.get("$top"), "$top");
        const skip = parseCount(q.get("$skip"), "$skip") ?? 0;
        const size = Math.min(top ?? prefs.maxPageSize ?? DEFAULT_PAGE, MAX_TOP);
        // What the reader sees (read views: private-item masking) is what $filter matches.
        const items = raw.map((ev) => store.view(principal.account, owner, ev));
        const matched = (filter ? items.filter(filter) : items).sort((a, b) => (order ? order(a, b) : 0) || defaultOrder(a, b));
        const page = size === 0 ? [] : matched.slice(skip, skip + size);
        const body: Record<string, unknown> = {
          "@odata.context": contextUrl(owner, select ? `${tail}(${[...select].join(",")})` : tail),
          value: page.map((ev) => renderEvent(ev, { prefs, select, expand, personal: personal(owner) })),
        };
        if (size > 0 && skip + size < matched.length) {
          const params = [...q.entries()].filter(([k]) => k !== "$skip");
          params.push(["$skip", String(skip + size)]);
          body["@odata.nextLink"] = rctx.link(buildUrl(`${rctx.url.origin}${rctx.url.pathname}`, params));
        }
        return odata(body);
      };

      const byStart = (a: StoredEvent, b: StoredEvent) => a.startMs - b.startMs || a.endMs - b.endMs || a.createdMs - b.createdMs || (a.immutableId < b.immutableId ? -1 : 1);
      const byCreation = (a: StoredEvent, b: StoredEvent) => a.createdMs - b.createdMs;

      const windowOf = (q: URLSearchParams): { startMs: number; endMs: number } => {
        const s = q.get("startDateTime");
        const e = q.get("endDateTime");
        if (s === null || e === null) {
          throw new GraphInputError("ErrorInvalidParameter", "This request requires a time window specified by the query string parameters StartDateTime and EndDateTime.");
        }
        const startMs = parseGraphDateTime(s);
        const endMs = parseGraphDateTime(e);
        if (Number.isNaN(startMs) || Number.isNaN(endMs)) {
          throw new GraphInputError("ErrorInvalidParameter", "The value of the StartDateTime or EndDateTime parameter is not a valid date-time.");
        }
        return { startMs, endMs };
      };

      const overlaps = (ev: { startMs: number; endMs: number }, w: { startMs: number; endMs: number }) =>
        ev.endMs === ev.startMs ? ev.startMs >= w.startMs && ev.startMs < w.endMs : ev.startMs < w.endMs && ev.endMs > w.startMs;

      for (const root of ROOTS) {
        const route = (name: string, method: string, tail: string, query: string[], handler: (rctx: RouteContext) => Response | Promise<Response>) =>
          ctx.route({ name: `${root.tag}.${name}`, method, host: GRAPH_HOST, path: `${root.prefix}${tail}`, query, headers: ["prefer"], handler: handle(handler) });

        route("calendarView", "GET", "/calendarView", ["startDateTime", "endDateTime", ...LIST_QUERY], (rctx) => {
          const { principal, owner } = mailbox(rctx, "read");
          const prefs = parsePrefer(rctx.request.headers.get("prefer"));
          const w = windowOf(rctx.url.searchParams);
          return listPage(rctx, principal, owner, prefs, store.instances(owner, w.startMs, w.endMs).filter((ev) => overlaps(ev, w)), byStart, "calendarView");
        });

        route("calendarView.delta", "GET", "/calendarView/delta", ["startDateTime", "endDateTime", "$expand", "$deltatoken", "$skiptoken"], (rctx) => {
          const { principal, owner } = mailbox(rctx, "read");
          const prefs = parsePrefer(rctx.request.headers.get("prefer"));
          const q = rctx.url.searchParams;
          const collection = store.collection(owner);
          const deltaToken = q.get("$deltatoken");
          const skipToken = q.get("$skiptoken");
          // Our tokens wrap the change log's with the client's known span:
          // `[s, l]` is the stretch of the log the client's previous round
          // listed from (its first page's sync point to its last page), so
          // any position an event held in it is one the client may have.
          // `a` is the point this round's own changes run to.
          let syncToken: string | null = null;
          let pageToken: string | null = null;
          let known: { s: number; l: number } | null = null;
          let at = store.changes.lastSeq(collection);
          let context: DeltaContext | undefined;
          if (deltaToken !== null || skipToken !== null) {
            for (const p of ["startDateTime", "endDateTime", "$expand"]) {
              if (q.has(p)) throw new FakeUnimplementedError({ kind: "behaviour", parameter: p, what: `${p} alongside a delta or skip token (a round keeps its first call's query)` });
            }
          }
          const span = (v: unknown) => (isObj(v) && typeof v.s === "number" && typeof v.l === "number" ? { s: v.s, l: v.l } : undefined);
          if (skipToken !== null) {
            const w = unwrap(skipToken);
            const k = w && w.k !== null ? span(w.k) : null;
            if (!w || typeof w.a !== "number" || k === undefined) throw new GraphInputError("BadRequest", "The skip token is not valid.");
            pageToken = w.t;
            known = k;
            at = w.a;
          } else if (deltaToken !== null) {
            const w = unwrap(deltaToken);
            const k = w && span(w);
            if (!w || !k) throw goneState(rctx);
            quirky.syncTokenGone(rctx, owner);
            syncToken = w.t;
            known = k;
          } else {
            const w = windowOf(q);
            const expandRaw = q.get("$expand");
            parseExpand(expandRaw);
            context = { startMs: w.startMs, endMs: w.endMs, expand: expandRaw };
          }
          const all = store.list(owner);
          let result;
          const isMaster = (ev: StoredEvent | undefined) => ev?.type === "seriesMaster";
          try {
            result = store.changes.sync<StoredEvent>({
              collection,
              syncToken,
              pageToken,
              pageSize: prefs.maxPageSize ?? DEFAULT_PAGE,
              ...(context ? { context: { ...context } } : {}),
              list: (c) => {
                const w = deltaContext(c);
                return store.instances(owner, w.startMs, w.endMs).filter((ev) => overlaps(ev, w));
              },
              // A changed series comes back as its master, expanded below.
              get: (id, c) => all.find((ev) => ev.immutableId === id && (isMaster(ev) || overlaps(ev, deltaContext(c)))),
              id: (ev) => ev.immutableId,
              sortKey: (ev) => ev.startMs,
            });
          } catch (err) {
            if (err instanceof SyncTokenError) throw goneState(rctx);
            if (err instanceof PageTokenError) throw new GraphInputError("BadRequest", "The skip token is not valid.");
            throw err;
          }
          const round = deltaContext(result.context);
          const expand = parseExpand(round.expand);
          const value: Record<string, unknown>[] = [];
          const emitted = new Set<string>();
          const item = (ev: StoredEvent) => {
            if (emitted.has(ev.immutableId)) return;
            emitted.add(ev.immutableId);
            value.push(renderEvent(store.view(principal.account, owner, ev), { prefs, select: null, expand, personal: personal(owner) }));
          };
          const removed = (id: string) => {
            if (emitted.has(id)) return;
            emitted.add(id);
            const rest = store.deletedRestId(owner, id) ?? store.get(owner, id)?.restId ?? restFormOf(id);
            value.push({ "@odata.type": "#microsoft.graph.event", id: prefs.immutableIds ? id : rest, "@removed": { reason: "deleted" } });
          };
          /** Occurrences of series `masterId` the client may hold (in the window somewhere in the known span). */
          const seenOccurrences = (masterId: string) =>
            known === null ? new Set<string>() : store.occurrencesSeen(owner, masterId, known.s, known.l, round.startMs, round.endMs);
          const liveIds = new Set(all.map((ev) => ev.immutableId));
          for (const entry of result.entries) {
            if (entry.kind === "item" && isMaster(entry.item)) {
              // A series edit: every occurrence it has now, and the ones it no longer has.
              const now = store.occurrencesOf(owner, entry.item, round.startMs, round.endMs);
              for (const ev of now) item(ev);
              const kept = new Set(now.map((ev) => ev.immutableId));
              for (const id of seenOccurrences(entry.id)) if (!kept.has(id) && !liveIds.has(id)) removed(id);
              continue;
            }
            if (entry.kind === "item") {
              item(entry.item);
              continue;
            }
            const positions = known === null ? [] : store.positionsBetween(owner, entry.id, known.s, known.l);
            if (positions.some((p) => p.series !== undefined)) {
              // A deleted series: its occurrences the client may hold.
              for (const id of seenOccurrences(entry.id)) if (!liveIds.has(id)) removed(id);
              continue;
            }
            // Gone or out of the window now: news only if the client may
            // have it, i.e. it was in the window somewhere in the known span
            // (for an occurrence, as its series had it).
            const occurrence = parseOccurrenceId(entry.id);
            const seen =
              positions.some((p) => !p.gone && overlaps(p, round)) || (occurrence !== null && seenOccurrences(occurrence.masterId).has(entry.id));
            if (seen) removed(entry.id);
          }
          const base = `${rctx.url.origin}${rctx.url.pathname}`;
          const body: Record<string, unknown> = { "@odata.context": `${GRAPH_ROOT}/$metadata#Collection(event)`, value };
          if (result.nextPageToken !== null) {
            body["@odata.nextLink"] = rctx.link(buildUrl(base, [["$skiptoken", encodeToken({ t: result.nextPageToken, k: known, a: at })]]));
          }
          if (result.nextSyncToken !== null) {
            body["@odata.deltaLink"] = rctx.link(buildUrl(base, [["$deltatoken", encodeToken({ t: result.nextSyncToken, s: at, l: store.changes.lastSeq(collection) })]]));
          }
          return odata(body);
        });
        route("events.list", "GET", "/events", LIST_QUERY, (rctx) => {
          const { principal, owner } = mailbox(rctx, "read");
          const prefs = parsePrefer(rctx.request.headers.get("prefer"));
          // Single events and series masters; occurrences and exceptions are calendarView's.
          return listPage(rctx, principal, owner, prefs, store.list(owner).filter((ev) => ev.type !== "exception"), byCreation, "events");
        });

        route("events.create", "POST", "/events", [], async (rctx) => {
          const { principal, owner } = mailbox(rctx, "write");
          const prefs = parsePrefer(rctx.request.headers.get("prefer"));
          const body = await readJson(rctx);
          quirky.createRejected(rctx, owner, body);
          const ev = store.create(owner, body);
          return odata({ "@odata.context": contextUrl(owner, "events/$entity"), ...renderEvent(store.view(principal.account, owner, ev), { prefs, select: null, expand: null, personal: personal(owner) }) }, 201);
        });

        route("events.get", "GET", "/events/:id", ["$select", "$expand"], (rctx) => {
          const { principal, owner } = mailbox(rctx, "read");
          const prefs = parsePrefer(rctx.request.headers.get("prefer"));
          const select = parseSelect(rctx.url.searchParams.get("$select"));
          const expand = parseExpand(rctx.url.searchParams.get("$expand"));
          const ev = findEvent(rctx, owner);
          return odata({
            "@odata.context": contextUrl(owner, select ? `events(${[...select].join(",")})/$entity` : "events/$entity"),
            ...renderEvent(store.view(principal.account, owner, ev), { prefs, select, expand, personal: personal(owner) }),
          });
        });

        route("events.update", "PATCH", "/events/:id", [], async (rctx) => {
          const { principal, owner } = mailbox(rctx, "write");
          const prefs = parsePrefer(rctx.request.headers.get("prefer"));
          const ev = findEvent(rctx, owner);
          const updated = store.update(owner, ev.immutableId, await readJson(rctx))!;
          return odata({ "@odata.context": contextUrl(owner, "events/$entity"), ...renderEvent(store.view(principal.account, owner, updated), { prefs, select: null, expand: null, personal: personal(owner) }) });
        });

        route("events.delete", "DELETE", "/events/:id", [], (rctx) => {
          const { owner } = mailbox(rctx, "write");
          parsePrefer(rctx.request.headers.get("prefer"));
          const ev = findEvent(rctx, owner);
          store.remove(owner, ev.immutableId);
          return new Response(null, { status: 204 });
        });
      }

      ctx.seedSection("graphCalendar", (value) => seed(ctx, value));
    },
  });
}

/** `{events: [{mailbox, iCalUId?, ...a POST /events body}]}`. */
function seed(ctx: ModuleContext, value: unknown): unknown {
  const store = graphCalendars(ctx);
  if (!isObj(value)) throw new Error("graphCalendar must be an object");
  for (const key of Object.keys(value)) if (key !== "events") throw new Error(`graphCalendar: unknown field ${JSON.stringify(key)}`);
  const events = value.events ?? [];
  if (!Array.isArray(events)) throw new Error("graphCalendar.events must be an array");
  let created = 0;
  for (const [i, raw] of events.entries()) {
    if (!isObj(raw)) throw new Error(`graphCalendar.events[${i}] must be an object`);
    const { mailbox, iCalUId, ...body } = raw;
    if (typeof mailbox !== "string") throw new Error(`graphCalendar.events[${i}].mailbox must be an address`);
    if (iCalUId !== undefined && typeof iCalUId !== "string") throw new Error(`graphCalendar.events[${i}].iCalUId must be a string`);
    const owner = ctx.directory.findAccount(MICROSOFT_PROVIDER, mailbox);
    if (!owner) throw new Error(`graphCalendar.events[${i}]: no Microsoft account ${mailbox}`);
    try {
      store.create(owner, body, { silent: true, ...(iCalUId !== undefined ? { iCalUId } : {}) });
    } catch (err) {
      if (err instanceof GraphInputError || err instanceof FakeUnimplementedError || err instanceof FakeHttpError) {
        throw new Error(`graphCalendar.events[${i}]: ${err.message}`);
      }
      throw err;
    }
    created++;
  }
  return { events: created };
}

export const graphCalendar: FakeModule = createGraphCalendarModule();
