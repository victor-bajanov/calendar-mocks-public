/**
 * Microsoft Graph sharing and directory (`graph-directory`), on
 * `graph.microsoft.com/v1.0`, under `/me` and `/users/{id | UPN}`:
 *
 * - `GET …/calendar` (the default calendar: `canEdit`, `owner`, ...) and
 *   `GET /me/calendars` (the default plus calendars the mailbox added).
 * - `GET/POST …/calendar/calendarPermissions`,
 *   `GET/PATCH/DELETE …/calendar/calendarPermissions/{id}`.
 * - `POST …/calendar/getSchedule`: free/busy per address, as the signed-in
 *   user may see it.
 * - `GET /users/{id | userPrincipalName}` and `GET /users` (`$filter`).
 *
 * Sharing (see sharing.ts) also governs the Graph calendar module's reads
 * and writes of another mailbox. Quirks `exchange_freebusy_stuck`, `hold_until_n`
 * (shared/hold.ts), `throttle`, `sharing_propagation_delay`. Seed
 * section `graphDirectory`. Mount after Entra and the Graph calendar.
 */

import { assertKnownFields, FakeHttpError, FakeUnimplementedError } from "../../core/errors.ts";
import { defineModule, type FakeModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { decodeToken, encodeToken } from "../../shared/tokens.ts";
import { quirks } from "../../shared/quirks.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { authenticateGraphRequest, graphError, requireGraphScope, type GraphPrincipal } from "../entra/graph-auth.ts";
import { defineGraphThrottle } from "../entra/graph-throttle.ts";
import { defineHoldUntilN } from "../../shared/hold.ts";
import { identityOf } from "../entra/identity.ts";
import { graphCalendars } from "../graph-calendar/store.ts";
import { buildUrl, GRAPH_HOST, GRAPH_ROOT, GraphInputError, odata, parsePrefer } from "../graph-calendar/wire.ts";
import { DEFAULT_ENTRY_ROLES, isRole, scheduleLevel, seesPrivate, canWrite, type Holding } from "./roles.ts";
import { parseScheduleRequest, scheduleError, scheduleInformation } from "./schedule.ts";
import { graphSharing } from "./sharing.ts";
import { mailOf, parseUserFilter, parseUserSelect, renderUser } from "./users.ts";

export const STUCK_QUIRK = "exchange_freebusy_stuck";
export const PROPAGATION_QUIRK = "sharing_propagation_delay";

/** `{ms?, calls?}`, at least one; the same params as the Google sharing module's quirk of this name. */
function propagationParams(raw: unknown): { ms?: number; calls?: number } {
  if (!isObj(raw) || Object.keys(raw).some((k) => k !== "ms" && k !== "calls")) throw new Error("params are {ms?, calls?}");
  const out: { ms?: number; calls?: number } = {};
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

const READ_CALENDAR_OWN = ["Calendars.ReadBasic", "Calendars.Read", "Calendars.ReadWrite", "Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];
const READ_CALENDAR_OTHER = ["Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];
const READ_PERMISSIONS = ["Calendars.Read", "Calendars.ReadWrite", "Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];
const WRITE_PERMISSIONS = ["Calendars.ReadWrite", "Calendars.ReadWrite.Shared"];
const READ_USERS_OTHER = ["User.ReadBasic.All", "User.Read.All"];
const READ_USERS_OWN = ["User.Read", ...READ_USERS_OTHER];

const ROOTS = [
  { prefix: "/v1.0/me", tag: "me" },
  { prefix: "/v1.0/users/:user", tag: "users" },
] as const;

/** Exchange's page size for calendar collections; Entra's for users. */
const CALENDAR_PAGE = 10;
const USER_PAGE = 100;
const MAX_USER_TOP = 999;

const CALENDAR_PROPERTIES = [
  "id",
  "name",
  "color",
  "hexColor",
  "isDefaultCalendar",
  "changeKey",
  "canShare",
  "canViewPrivateItems",
  "canEdit",
  "isRemovable",
  "isTallyingResponses",
  "allowedOnlineMeetingProviders",
  "defaultOnlineMeetingProvider",
  "owner",
];

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function b64url(s: string): string {
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function parseCalendarSelect(raw: string | null): string[] | null {
  if (raw === null || raw.trim() === "") return null;
  const out = ["id"];
  for (const name of raw.split(",").map((s) => s.trim())) {
    if (!CALENDAR_PROPERTIES.includes(name)) {
      throw new GraphInputError("RequestBroker--ParseUri", `Could not find a property named '${name}' on type 'Microsoft.OutlookServices.Calendar'.`);
    }
    if (!out.includes(name)) out.push(name);
  }
  return out;
}

function parseCount(raw: string | null, name: string, max: number, code: string): number | undefined {
  if (raw === null) return undefined;
  if (!/^\d+$/.test(raw) || Number(raw) < 0 || Number(raw) > max) throw new GraphInputError(code, `Invalid value '${raw}' for ${name}.`);
  return Number(raw);
}

export function createGraphDirectoryModule(): FakeModule {
  return defineModule({
    name: "graph-directory",
    setup(ctx) {
      const sharing = graphSharing(ctx);
      const store = graphCalendars(ctx);
      const q = quirks(ctx);
      defineGraphThrottle(ctx, q, "getSchedule, calendar, calendars, calendarPermissions and users requests");
      defineHoldUntilN(q, {
        what: "Graph directory reads (getSchedule, and any GET: calendars, calendarPermissions, users)",
        cites:
          "Microsoft Graph calendar reads carry no isolation between callers: two clients that each read free time and then create can both see the slot free " +
          "(a check-then-act race); the hold makes the overlap certain instead of a matter of timing",
        isRead: (rctx) => rctx.route.endsWith(".getSchedule"),
      });
      q.define({
        name: STUCK_QUIRK,
        description:
          "getSchedule answers every schedule (or, scoped by account, the named mailboxes as targets) with ErrorNoFreeBusyAccess, whatever the sharing says",
        cites:
          "live 2026-11-17 (Exchange Online): after repeated My Organization calendarPermissions changes, getSchedule returned 5037 ErrorNoFreeBusyAccess for one mailbox to every tenant user for about 2 h while Outlook showed sharing on",
      });
      q.define<{ ms?: number; calls?: number }>({
        name: PROPAGATION_QUIRK,
        description:
          "a new user calendarPermission, or a role raised, reaches the grantee (events, getSchedule) only after {ms} of fake time " +
          "and/or {calls} access checks; the permission list shows it at once. Scope by the account making the change",
        cites:
          "Exchange Online calendar sharing: a new or raised permission can take minutes to reach the recipient " +
          "(Microsoft Support, \"Calendar sharing in Microsoft 365\"); seen live as getSchedule and delegated reads lagging a fresh share",
        params: propagationParams,
      });
      const delayFor = (rctx: RouteContext, owner: Account) => () =>
        q.check<{ ms?: number; calls?: number }>(PROPAGATION_QUIRK, { account: owner, route: `${rctx.module}/${rctx.route}`, caller: rctx.caller });

      const fail = (rctx: RouteContext, status: number, code: string, message: string) => graphError(ctx, rctx.request, status, code, message);

      const handle =
        (fn: (rctx: RouteContext) => Response | Promise<Response>) =>
        async (rctx: RouteContext): Promise<Response> => {
          try {
            parsePrefer(rctx.request.headers.get("prefer"));
            return await fn(rctx);
          } catch (err) {
            if (err instanceof GraphInputError) throw fail(rctx, err.status, err.code, err.message);
            throw err;
          }
        };

      const route = (name: string, method: string, path: string, query: string[], handler: (rctx: RouteContext) => Response | Promise<Response>) =>
        ctx.route({ name, method, host: GRAPH_HOST, path, query, headers: ["prefer"], handler: handle(handler) });

      const work = (a: Account) => !identityOf(ctx.directory, a).msa;
      const same = (a: Account, b: Account) => accountRef(a) === accountRef(b);

      /** `/users/{user}` of the Outlook routes (object id, UPN or alias, in the tenant), as the calendar module resolves it. */
      const mailboxUser = (rctx: RouteContext, principal: GraphPrincipal, raw: string): Account => {
        const dir = ctx.directory;
        const key = raw.trim();
        const account =
          dir.findBySubject(MICROSOFT_PROVIDER, key) ??
          dir.findBySubject(MICROSOFT_PROVIDER, key.toLowerCase()) ??
          (key.includes("@") ? dir.findAccount(MICROSOFT_PROVIDER, key) : undefined);
        if (account === undefined || (!same(account, principal.account) && identityOf(dir, account).tid !== principal.tenantId)) {
          throw fail(rctx, 404, "ErrorInvalidUser", `The requested user '${raw}' is invalid.`);
        }
        return account;
      };

      /** The calendar's owner for an Outlook route, with scopes checked. */
      const target = (rctx: RouteContext, own: readonly string[], other: readonly string[]): { principal: GraphPrincipal; owner: Account } => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        const user = rctx.params.user;
        const owner = user === undefined ? principal.account : mailboxUser(rctx, principal, user);
        requireGraphScope(ctx, rctx.request, principal, same(owner, principal.account) ? own : other);
        return { principal, owner };
      };

      const denied = (rctx: RouteContext) => fail(rctx, 403, "ErrorAccessDenied", "Access is denied. Check credentials and try again.");

      const readJson = async (rctx: RouteContext): Promise<unknown> => {
        try {
          return JSON.parse(await rctx.request.text()) as unknown;
        } catch {
          throw new GraphInputError("BadRequest", "Unable to read JSON request payload. Please ensure Content-Type header is set and payload is of valid JSON format.");
        }
      };

      // ---- calendars -------------------------------------------------------

      const calendarId = (owner: Account, viewer: Account) =>
        `AAMkA${b64url(same(owner, viewer) ? `calendar:${accountRef(owner)}` : `calendar:${accountRef(owner)}:link:${accountRef(viewer)}`)}=`;

      const renderCalendar = (owner: Account, viewer: Account, holding: Holding, isDefault: boolean, select: string[] | null) => {
        const own = same(owner, viewer);
        const all: Record<string, unknown> = {
          id: calendarId(owner, viewer),
          name: isDefault ? "Calendar" : owner.displayName,
          color: "auto",
          hexColor: "",
          isDefaultCalendar: isDefault,
          changeKey: b64url(`ck:${accountRef(owner)}`).slice(0, 28),
          canShare: own,
          canViewPrivateItems: seesPrivate(holding),
          canEdit: own || canWrite(holding),
          isRemovable: !isDefault,
          isTallyingResponses: own,
          allowedOnlineMeetingProviders: ["teamsForBusiness"],
          defaultOnlineMeetingProvider: "teamsForBusiness",
          owner: { name: owner.displayName, address: mailOf(owner) },
        };
        const out: Record<string, unknown> = {};
        for (const k of select ?? CALENDAR_PROPERTIES) out[k] = all[k];
        return out;
      };

      for (const root of ROOTS) {
        route(`${root.tag}.calendar.get`, "GET", `${root.prefix}/calendar`, ["$select"], (rctx) => {
          const { principal, owner } = target(rctx, READ_CALENDAR_OWN, READ_CALENDAR_OTHER);
          const select = parseCalendarSelect(rctx.url.searchParams.get("$select"));
          if (!store.canAccess(principal.account, owner, "read")) throw denied(rctx);
          const tail = select ? `calendar(${select.filter((s) => s !== "id").join(",")})` : "calendar";
          return odata({
            "@odata.context": `${GRAPH_ROOT}/$metadata#users('${owner.subject}')/${tail}/$entity`,
            ...renderCalendar(owner, principal.account, sharing.holding(principal.account, owner), true, select),
          });
        });
      }

      route("me.calendars.list", "GET", "/v1.0/me/calendars", ["$select", "$top", "$skip"], (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        requireGraphScope(ctx, rctx.request, principal, READ_CALENDAR_OWN);
        const qs = rctx.url.searchParams;
        const select = parseCalendarSelect(qs.get("$select"));
        const top = parseCount(qs.get("$top"), "$top", 1000, "ErrorInvalidParameter");
        const skip = parseCount(qs.get("$skip"), "$skip", Number.MAX_SAFE_INTEGER, "ErrorInvalidParameter") ?? 0;
        const me = principal.account;
        const all = [renderCalendar(me, me, "owner", true, select)];
        for (const link of sharing.links(me)) {
          const owner = ctx.directory.findByRef(link.owner);
          if (owner) all.push(renderCalendar(owner, me, link.role, false, select));
        }
        const size = top ?? CALENDAR_PAGE;
        const page = all.slice(skip, skip + size);
        const tail = select ? `calendars(${select.filter((s) => s !== "id").join(",")})` : "calendars";
        const body: Record<string, unknown> = { "@odata.context": `${GRAPH_ROOT}/$metadata#users('${me.subject}')/${tail}`, value: page };
        if (size > 0 && skip + size < all.length) {
          const params = [...qs.entries()].filter(([k]) => k !== "$skip");
          params.push(["$skip", String(skip + size)]);
          body["@odata.nextLink"] = rctx.link(buildUrl(`${rctx.url.origin}${rctx.url.pathname}`, params));
        }
        return odata(body);
      });

      // ---- calendarPermissions ---------------------------------------------

      const permissionsOwner = (rctx: RouteContext, scopes: readonly string[]): Account => {
        const { principal, owner } = target(rctx, scopes, scopes);
        if (!same(owner, principal.account)) throw denied(rctx);
        return owner;
      };
      const notFound = (rctx: RouteContext) => fail(rctx, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
      const permContext = (owner: Account, entity: boolean) =>
        `${GRAPH_ROOT}/$metadata#users('${owner.subject}')/calendar/calendarPermissions${entity ? "/$entity" : ""}`;

      for (const root of ROOTS) {
        const base = `${root.prefix}/calendar/calendarPermissions`;
        route(`${root.tag}.calendarPermissions.list`, "GET", base, [], (rctx) => {
          const owner = permissionsOwner(rctx, READ_PERMISSIONS);
          return odata({ "@odata.context": permContext(owner, false), value: sharing.permissions(owner) });
        });
        route(`${root.tag}.calendarPermissions.create`, "POST", base, [], async (rctx) => {
          const owner = permissionsOwner(rctx, WRITE_PERMISSIONS);
          const body = await readJson(rctx);
          if (!isObj(body)) throw new GraphInputError("ErrorInvalidParameter", "The request body must be a calendarPermission.");
          assertKnownFields(body, ["emailAddress", "role", "isInsideOrganization", "isRemovable"], "POST calendarPermissions");
          const email = body.emailAddress;
          if (!isObj(email) || typeof email.address !== "string" || !email.address.includes("@")) {
            throw new GraphInputError("ErrorInvalidParameter", "emailAddress.address is required.");
          }
          assertKnownFields(email, ["address", "name"], "POST calendarPermissions emailAddress");
          if (!isRole(body.role)) throw new GraphInputError("ErrorInvalidParameter", `role must be one of the calendarRoleType values.`);
          const created = sharing.create(owner, email.address, body.role, delayFor(rctx, owner));
          return odata({ "@odata.context": permContext(owner, true), ...created }, 201);
        });
        route(`${root.tag}.calendarPermissions.get`, "GET", `${base}/:id`, [], (rctx) => {
          const owner = permissionsOwner(rctx, READ_PERMISSIONS);
          const p = sharing.permission(owner, rctx.params.id!);
          if (!p) throw notFound(rctx);
          return odata({ "@odata.context": permContext(owner, true), ...p });
        });
        route(`${root.tag}.calendarPermissions.update`, "PATCH", `${base}/:id`, [], async (rctx) => {
          const owner = permissionsOwner(rctx, WRITE_PERMISSIONS);
          const body = await readJson(rctx);
          if (!isObj(body)) throw new GraphInputError("ErrorInvalidParameter", "The request body must be a calendarPermission.");
          assertKnownFields(body, ["role", "emailAddress", "isInsideOrganization", "isRemovable", "allowedRoles", "id"], "PATCH calendarPermissions/{id}");
          if (Object.keys(body).some((k) => k !== "role")) throw new GraphInputError("ErrorInvalidParameter", "Only the role of a calendarPermission can be updated.");
          if (!isRole(body.role)) throw new GraphInputError("ErrorInvalidParameter", "role must be one of the calendarRoleType values.");
          if (!sharing.permission(owner, rctx.params.id!)) throw notFound(rctx);
          const p = sharing.setRole(owner, rctx.params.id!, body.role, delayFor(rctx, owner))!;
          return odata({ "@odata.context": permContext(owner, true), ...p });
        });
        route(`${root.tag}.calendarPermissions.delete`, "DELETE", `${base}/:id`, [], (rctx) => {
          const owner = permissionsOwner(rctx, WRITE_PERMISSIONS);
          if (!sharing.remove(owner, rctx.params.id!)) throw notFound(rctx);
          return new Response(null, { status: 204 });
        });
      }

      // ---- getSchedule -----------------------------------------------------

      for (const root of ROOTS) {
        route(`${root.tag}.getSchedule`, "POST", `${root.prefix}/calendar/getSchedule`, [], async (rctx) => {
          const { principal, owner } = target(rctx, READ_CALENDAR_OWN, READ_CALENDAR_OTHER);
          if (!store.canAccess(principal.account, owner, "read")) throw denied(rctx);
          const req = parseScheduleRequest(await readJson(rctx));
          const me = principal.account;
          const value = req.schedules.map((id) => {
            const account = ctx.directory.findAccount(MICROSOFT_PROVIDER, id.trim());
            if (q.check(STUCK_QUIRK, { account: account ?? null, route: `${rctx.module}/${rctx.route}`, caller: rctx.caller }) !== undefined) {
              return scheduleError(id, "ErrorNoFreeBusyAccess", noAccessMessage(me, id));
            }
            if (!account) {
              return scheduleError(
                id,
                "ErrorMailRecipientNotFound",
                `Microsoft.Exchange.InfoWorker.Common.Availability.MailRecipientNotFoundException: Unable to resolve e-mail address ${id} to an Active Directory object.`,
              );
            }
            // No organisation relationship: another tenant or a personal mailbox shows nothing.
            const reachable = same(account, me) || (work(me) && work(account) && identityOf(ctx.directory, account).tid === principal.tenantId);
            const holding = reachable ? sharing.holding(me, account, true) : "none";
            const level = scheduleLevel(holding);
            if (level === "none") return scheduleError(id, "ErrorNoFreeBusyAccess", noAccessMessage(me, id));
            return scheduleInformation(id, store.instances(account, req.startMs, req.endMs), req, level, holding);
          });
          return odata({ "@odata.context": `${GRAPH_ROOT}/$metadata#Collection(microsoft.graph.scheduleInformation)`, value });
        });
      }

      // ---- directory -------------------------------------------------------

      const directoryDenied = (rctx: RouteContext) => fail(rctx, 403, "Authorization_RequestDenied", "Insufficient privileges to complete the operation.");
      const holds = (principal: GraphPrincipal, anyOf: readonly string[]) => {
        const held = new Set(principal.scopes.map((s) => s.toLowerCase()));
        return anyOf.some((s) => held.has(s.toLowerCase()));
      };
      /** Users the principal's directory holds: their tenant's work accounts (a personal account sees only itself). */
      const directoryOf = (principal: GraphPrincipal): Account[] =>
        principal.msa
          ? [principal.account]
          : ctx.directory.accounts().filter((a) => a.provider === MICROSOFT_PROVIDER && work(a) && identityOf(ctx.directory, a).tid === principal.tenantId);

      route("users.get", "GET", "/v1.0/users/:user", ["$select"], (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        const raw = rctx.params.user!.trim();
        const lower = raw.toLowerCase();
        const account = directoryOf(principal).find((a) => a.subject.toLowerCase() === lower || a.address.toLowerCase() === lower);
        const own = account !== undefined && same(account, principal.account);
        if (!holds(principal, own ? READ_USERS_OWN : READ_USERS_OTHER)) throw directoryDenied(rctx);
        const select = parseUserSelect(rctx.url.searchParams.get("$select"));
        if (!account) {
          throw fail(rctx, 404, "Request_ResourceNotFound", `Resource '${raw}' does not exist or one of its queried reference-property objects are not present.`);
        }
        return odata({ "@odata.context": `${GRAPH_ROOT}/$metadata#users${select ? `(${select.join(",")})` : ""}/$entity`, ...renderUser(account, select) });
      });

      route("users.list", "GET", "/v1.0/users", ["$filter", "$select", "$top", "$count", "$skiptoken"], (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        if (!holds(principal, READ_USERS_OTHER)) throw directoryDenied(rctx);
        const qs = rctx.url.searchParams;
        const select = parseUserSelect(qs.get("$select"));
        const filter = parseUserFilter(qs.get("$filter"));
        const topRaw = qs.get("$top");
        if (topRaw !== null && (!/^\d+$/.test(topRaw) || Number(topRaw) < 1 || Number(topRaw) > MAX_USER_TOP)) {
          throw new GraphInputError("Request_BadRequest", `Invalid page size specified: '${topRaw}'. Must be between 1 and ${MAX_USER_TOP} inclusive.`);
        }
        const countRaw = qs.get("$count");
        if (countRaw !== null && countRaw !== "true" && countRaw !== "false") throw new GraphInputError("Request_BadRequest", `Invalid value '${countRaw}' for $count.`);
        const count = countRaw === "true";
        if (count && rctx.request.headers.get("consistencylevel")?.toLowerCase() !== "eventual") {
          throw new GraphInputError("Request_BadRequest", "$count is not currently supported without the ConsistencyLevel: eventual header.");
        }
        let offset = 0;
        const skipRaw = qs.get("$skiptoken");
        if (skipRaw !== null) {
          const t = decodeToken(skipRaw);
          if (!isObj(t) || typeof t.o !== "number") throw new GraphInputError("Request_BadRequest", "The specified page token value has expired or is invalid.");
          offset = t.o;
        }
        const matched = directoryOf(principal).filter((a) => (filter ? filter(a) : true));
        const size = topRaw === null ? USER_PAGE : Number(topRaw);
        const page = matched.slice(offset, offset + size);
        const body: Record<string, unknown> = { "@odata.context": `${GRAPH_ROOT}/$metadata#users${select ? `(${select.join(",")})` : ""}` };
        if (count) body["@odata.count"] = matched.length;
        if (offset + size < matched.length) {
          const params = [...qs.entries()].filter(([k]) => k !== "$skiptoken");
          params.push(["$skiptoken", encodeToken({ o: offset + size })]);
          body["@odata.nextLink"] = rctx.link(buildUrl(`${rctx.url.origin}${rctx.url.pathname}`, params));
        }
        body.value = page.map((a) => renderUser(a, select));
        return odata(body);
      });

      ctx.seedSection("graphDirectory", (value) => seed(ctx, value));
    },
  });
}

function noAccessMessage(requester: Account, target: string): string {
  return `Microsoft.Exchange.InfoWorker.Common.Availability.NoFreeBusyAccessException: No free/busy access, Requester: ${requester.address}, Target: ${target}.`;
}

/**
 * `{permissions?: [{mailbox, address, role}], defaults?: [{mailbox,
 * organization?, anonymous?}], sharedCalendars?: [{mailbox, owner}]}`.
 */
function seed(ctx: ModuleContext, value: unknown): unknown {
  const sharing = graphSharing(ctx);
  if (!isObj(value)) throw new Error("graphDirectory must be an object");
  for (const key of Object.keys(value)) {
    if (!["permissions", "defaults", "sharedCalendars"].includes(key)) throw new Error(`graphDirectory: unknown field ${JSON.stringify(key)}`);
  }
  const list = (key: string): Record<string, unknown>[] => {
    const v = value[key] ?? [];
    if (!Array.isArray(v) || !v.every(isObj)) throw new Error(`graphDirectory.${key} must be a list of objects`);
    return v;
  };
  const account = (where: string, address: unknown): Account => {
    if (typeof address !== "string") throw new Error(`${where} must be an address`);
    const a = ctx.directory.findAccount(MICROSOFT_PROVIDER, address);
    if (!a) throw new Error(`${where}: no Microsoft account ${address}`);
    return a;
  };
  const wrap = <T>(where: string, fn: () => T): T => {
    try {
      return fn();
    } catch (err) {
      if (err instanceof GraphInputError || err instanceof FakeHttpError || err instanceof FakeUnimplementedError) throw new Error(`${where}: ${err.message}`);
      throw err;
    }
  };
  const counts = { permissions: 0, defaults: 0, sharedCalendars: 0 };
  for (const [i, d] of list("defaults").entries()) {
    const where = `graphDirectory.defaults[${i}]`;
    const owner = account(`${where}.mailbox`, d.mailbox);
    for (const [field, id] of [
      ["organization", "RGVmYXVsdA=="],
      ["anonymous", "QW5vbnltb3Vz"],
    ] as const) {
      const role = d[field];
      if (role === undefined) continue;
      if (!isRole(role) || !DEFAULT_ENTRY_ROLES.includes(role)) throw new Error(`${where}.${field} must be one of ${DEFAULT_ENTRY_ROLES.join(", ")}`);
      if (!wrap(where, () => sharing.setRole(owner, id, role))) throw new Error(`${where}: ${owner.address} is a personal mailbox, which has no ${field} entry`);
    }
    counts.defaults++;
  }
  for (const [i, p] of list("permissions").entries()) {
    const where = `graphDirectory.permissions[${i}]`;
    const owner = account(`${where}.mailbox`, p.mailbox);
    if (typeof p.address !== "string") throw new Error(`${where}.address must be an address`);
    if (!isRole(p.role)) throw new Error(`${where}.role must be a calendarRoleType`);
    const role = p.role;
    wrap(where, () => sharing.create(owner, p.address as string, role));
    counts.permissions++;
  }
  for (const [i, l] of list("sharedCalendars").entries()) {
    const where = `graphDirectory.sharedCalendars[${i}]`;
    sharing.addLink(account(`${where}.mailbox`, l.mailbox), account(`${where}.owner`, l.owner));
    counts.sharedCalendars++;
  }
  return counts;
}

export const graphDirectory: FakeModule = createGraphDirectoryModule();
