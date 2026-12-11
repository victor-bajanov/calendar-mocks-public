/**
 * Microsoft Graph change-notification subscriptions (`graph-subscriptions`)
 * for Outlook events, on `graph.microsoft.com/v1.0/subscriptions`.
 *
 * - `POST /subscriptions`: validates the body, the resource and the
 *   caller's access, then runs Graph's validation handshake against
 *   `notificationUrl` (and `lifecycleNotificationUrl`) through
 *   `ctx.outbound` before answering 201; a failed handshake is Graph's 400
 *   `ValidationError` and creates nothing.
 * - `GET`/`PATCH`/`DELETE /subscriptions/{id}`: the creator's own (same
 *   user, same app); a renewal moves `expirationDateTime` (no handshake
 *   unless `notificationUrl` changes).
 * - Every create, update and delete of an event in a watched mailbox, by
 *   anyone, queues one change notification per live subscription through
 *   the shared webhook dispatcher; expiry or deletion stops delivery.
 * - Lifecycle notifications are sent on demand from the control plane
 *   (`POST /__fake/graph/subscriptions/lifecycle`).
 *
 * Quirks: `subscription_refused` (alias `graph_subscription_refused`),
 * Graph refuses the create (a delegated or shared mailbox);
 * `graph_no_delete_notifications`, a deletion in a watched mailbox sends no
 * notification (a delegated principal). See README.md for the wire details.
 */

import { assertKnownFields, FakeHttpError, FakeUnimplementedError, json } from "../../core/errors.ts";
import { defineModule, type FakeModule } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { isLoopbackHost } from "../../core/control.ts";
import { accountRef, type Account, type Json } from "../../core/store.ts";
import { quirks } from "../../shared/quirks.ts";
import { webhooks, type DeliverySpec, type Subscription } from "../../shared/webhooks.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { authenticateGraphRequest, graphError, requireGraphScope, type GraphPrincipal } from "../entra/graph-auth.ts";
import { identityOf } from "../entra/identity.ts";
import { graphCalendars, type GraphCalendarWrite } from "../graph-calendar/store.ts";
import { formatTimestamp, GRAPH_HOST, GRAPH_ROOT, odata, parseGraphDateTime, parsePrefer } from "../graph-calendar/wire.ts";

const MODULE = "graph-subscriptions";
const NO_DELETES_QUIRK = "graph_no_delete_notifications";

/** Outlook events' longest subscription, in minutes from now. */
export const GRAPH_SUBSCRIPTION_MAX_MINUTES = 4230;
/** How long the subscriber has to answer the validation request (real time). */
export const GRAPH_VALIDATION_TIMEOUT_MS = 10_000;

const CHANGE_TYPES = ["created", "updated", "deleted"] as const;
const TLS_VERSIONS = ["v1_0", "v1_1", "v1_2", "v1_3"];
const CREATE_FIELDS = [
  "changeType",
  "notificationUrl",
  "lifecycleNotificationUrl",
  "resource",
  "expirationDateTime",
  "clientState",
  "latestSupportedTlsVersion",
  "includeResourceData",
];
const PATCH_FIELDS = ["expirationDateTime", "notificationUrl"];
const LIFECYCLE_EVENTS = ["reauthorizationRequired", "subscriptionRemoved", "missed"];
const CLIENT_STATE_MAX = 128;

const READ_OWN = ["Calendars.ReadBasic", "Calendars.Read", "Calendars.ReadWrite", "Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];
const READ_OTHER = ["Calendars.Read.Shared", "Calendars.ReadWrite.Shared"];

/** Graph resources the fake knows of but doesn't model as subscriptions. */
const NOT_MODELLED_TAILS = new Set(["messages", "mailfolders", "contacts", "calendars"]);

/** What a subscription carries beyond the dispatcher's neutral fields. */
interface SubMeta {
  [key: string]: Json;
  resource: string;
  changeType: string;
  clientState: string | null;
  lifecycleUrl: string | null;
  tls: string;
  tenantId: string;
  applicationId: string;
  creatorRef: string;
  creatorId: string;
  immutableIds: boolean;
}

interface RefusedParams {
  [key: string]: Json;
  status: number;
  code: string;
}

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

const STATUS_TEXT: Record<number, string> = { 400: "BadRequest; Reason: Bad Request", 403: "Forbidden; Reason: Forbidden" };

/** The dispatcher key for a mailbox's events. */
const eventsKey = (owner: Account) => `graph-events:${accountRef(owner)}`;

/** Graph refusing to create a subscription (a delegated mailbox it won't watch). */
export const REFUSED_QUIRK = "subscription_refused";
/** The same quirk under the name the quirk catalogue uses. */
export const REFUSED_QUIRK_ALIAS = "graph_subscription_refused";

export function createGraphSubscriptionsModule(): FakeModule {
  return defineModule({
    name: MODULE,
    setup(ctx) {
      const store = graphCalendars(ctx);
      const hooks = webhooks(ctx);
      const q = quirks(ctx);
      const refusedCites =
        "Microsoft Graph change notifications: Outlook resources in a shared or delegated mailbox can't always be subscribed to; " +
        "a subscriber falls back to polling the calendar";
      const refusedParams = (raw: unknown): RefusedParams => {
        if (raw === undefined || raw === null) return { status: 403, code: "ExtensionError" };
        if (!isObj(raw) || Object.keys(raw).some((k) => k !== "status" && k !== "code")) throw new Error("params are {status?, code?}");
        const status = raw.status ?? 403;
        const code = raw.code ?? "ExtensionError";
        if (status !== 400 && status !== 403) throw new Error("status is 400 or 403");
        if (typeof code !== "string" || code === "") throw new Error("code is a non-empty string");
        return { status, code };
      };
      q.define<RefusedParams>({
        name: REFUSED_QUIRK,
        description: "Graph refuses to create a subscription: {status} (403 or 400, default 403) with {code} (default ExtensionError)",
        cites: refusedCites,
        params: refusedParams,
      });
      // The quirk catalogue's name for the same behaviour: an alias, so either name works.
      q.define<RefusedParams>({
        name: REFUSED_QUIRK_ALIAS,
        description: `alias of ${REFUSED_QUIRK}: Graph refuses to create a subscription: {status} (403 or 400, default 403) with {code} (default ExtensionError)`,
        cites: refusedCites,
        params: refusedParams,
      });

      q.define({
        name: NO_DELETES_QUIRK,
        description:
          "a deletion in a watched mailbox sends no change notification (creates and updates still do; delta still reports it); " +
          "scoped by the mailbox's owner",
        cites:
          "live delegated-access runs: a delegated Microsoft principal never reported deletions to the delegate's sync, so a hand-deleted " +
          "event was only noticed by other means; Microsoft Graph change notifications are best-effort and not every change is guaranteed a notification",
      });

      const fail = (rctx: RouteContext, status: number, code: string, message: string) => graphError(ctx, rctx.request, status, code, message);
      const invalid = (rctx: RouteContext, message: string) => fail(rctx, 400, "InvalidRequest", message);
      const notFound = (rctx: RouteContext) => fail(rctx, 404, "ResourceNotFound", "The object was not found.");

      const readJson = async (rctx: RouteContext): Promise<Record<string, unknown>> => {
        const text = await rctx.request.text();
        let body: unknown;
        try {
          body = JSON.parse(text);
        } catch {
          throw fail(rctx, 400, "BadRequest", "Unable to read JSON request payload. Please ensure Content-Type header is set and payload is of valid JSON format.");
        }
        if (!isObj(body)) throw fail(rctx, 400, "BadRequest", "The request payload must be a JSON object.");
        return body;
      };

      /** A notification address: https anywhere, http only on a loopback host (a local subscriber). */
      const checkUrl = (rctx: RouteContext, field: string, value: unknown): string => {
        let url: URL | undefined;
        if (typeof value === "string") {
          try {
            url = new URL(value);
          } catch {
            url = undefined;
          }
        }
        const ok = url !== undefined && (url.protocol === "https:" || (url.protocol === "http:" && isLoopbackHost(url.hostname)));
        if (!ok) throw invalid(rctx, `The ${field} must be an absolute HTTPS URL.`);
        return value as string;
      };

      const checkExpiry = (rctx: RouteContext, value: unknown): number => {
        if (value === undefined || value === null) throw invalid(rctx, "expirationDateTime is a required property for subscription creation.");
        const ms = typeof value === "string" ? parseGraphDateTime(value) : NaN;
        if (Number.isNaN(ms)) throw invalid(rctx, "The expirationDateTime is not a valid date-time.");
        const now = ctx.clock.now();
        if (ms <= now) throw invalid(rctx, "Subscription expiration must be in the future.");
        if (ms > now + GRAPH_SUBSCRIPTION_MAX_MINUTES * 60_000) {
          throw invalid(rctx, `Subscription expiration can only be ${GRAPH_SUBSCRIPTION_MAX_MINUTES} minutes in the future.`);
        }
        return ms;
      };

      /** The account `users/{x}` names, as the principal may see it. */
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

      /** The mailbox whose events `resource` watches. */
      const resolveResource = (rctx: RouteContext, principal: GraphPrincipal, resource: string): Account => {
        if (resource.includes("?")) throw new FakeUnimplementedError({ what: `subscription resource with a query (${resource})` });
        const segs = resource.replace(/^\//, "").split("/");
        const root = segs[0]?.toLowerCase();
        let owner: Account;
        let tail: string[];
        if (root === "me") {
          owner = principal.account;
          tail = segs.slice(1);
        } else if (root === "users" && segs.length >= 2 && segs[1] !== "") {
          owner = resolveUser(rctx, principal, decodeURIComponent(segs[1]!));
          tail = segs.slice(2);
        } else {
          throw new FakeUnimplementedError({ what: `subscription resource ${JSON.stringify(resource)} (only a mailbox's events are modelled)` });
        }
        const t = tail.map((s) => s.toLowerCase());
        const events = (t.length === 1 && t[0] === "events") || (t.length === 2 && t[0] === "calendar" && t[1] === "events");
        if (!events) {
          if (t.length > 0 && NOT_MODELLED_TAILS.has(t[0]!)) {
            throw new FakeUnimplementedError({ what: `subscription resource ${JSON.stringify(resource)} (only a mailbox's default-calendar events are modelled)` });
          }
          throw invalid(rctx, `The resource '${resource}' is not supported for subscriptions.`);
        }
        return owner;
      };

      /**
       * Graph's validation handshake: POST `url?validationToken=…`, expecting
       * 200 with the token echoed as text/plain within the timeout. Resolves
       * to null when it passed, else Graph's error message.
       */
      const handshake = async (url: string): Promise<string | null> => {
        const token = `Validation: Testing client application reachability for subscription Request-Id: ${ctx.ids.uuid("graph.subscription.validation")}`;
        const target = `${url}${url.includes("?") ? "&" : "?"}validationToken=${encodeURIComponent(token).replace(/%20/g, "+")}`;
        const NOT_OK = "Subscription validation request failed. Notification endpoint must respond with 200 OK to validation request.";
        const MISMATCH = "Subscription validation request failed. Response must exactly match validationToken query parameter.";
        const abort = new AbortController();
        let timer: ReturnType<typeof setTimeout> | undefined;
        const timeout = new Promise<string>((resolve) => {
          timer = setTimeout(() => {
            abort.abort();
            resolve("Subscription validation request timeout.");
          }, GRAPH_VALIDATION_TIMEOUT_MS);
        });
        const call = (async (): Promise<string | null> => {
          const res = await ctx.outbound(
            new Request(target, { method: "POST", headers: { "content-type": "text/plain; charset=utf-8" }, signal: abort.signal }),
            { label: "subscriptions.validate" },
          );
          const text = await res.text();
          if (res.status !== 200) return NOT_OK;
          if (!(res.headers.get("content-type") ?? "").toLowerCase().startsWith("text/plain") || text !== token) return MISMATCH;
          return null;
        })().catch(() => NOT_OK);
        try {
          return await Promise.race([call, timeout]);
        } finally {
          clearTimeout(timer);
        }
      };

      const validateAll = async (rctx: RouteContext, urls: (string | null)[]): Promise<void> => {
        for (const url of urls) {
          if (url === null) continue;
          const error = await handshake(url);
          if (error !== null) throw fail(rctx, 400, "ValidationError", error);
        }
      };

      const metaOf = (sub: Subscription) => sub.meta as SubMeta;

      const render = (sub: Subscription) => {
        const m = metaOf(sub);
        return {
          "@odata.context": `${GRAPH_ROOT}/$metadata#subscriptions/$entity`,
          id: sub.id,
          resource: m.resource,
          applicationId: m.applicationId,
          changeType: m.changeType,
          clientState: m.clientState,
          notificationUrl: sub.address,
          notificationQueryOptions: null,
          lifecycleNotificationUrl: m.lifecycleUrl,
          expirationDateTime: formatTimestamp(sub.expiresAtMs!),
          creatorId: m.creatorId,
          includeResourceData: null,
          latestSupportedTlsVersion: m.tls,
          encryptionCertificate: null,
          encryptionCertificateId: null,
          notificationUrlAppId: null,
        };
      };

      const isLive = (sub: Subscription) => sub.expiresAtMs === null || sub.expiresAtMs > ctx.clock.now();

      /** One of this module's subscriptions, live; an expired one is gone (Graph removes it). */
      const liveSub = (id: string): Subscription | undefined => {
        const sub = hooks.get(id);
        if (!sub || sub.module !== MODULE) return undefined;
        if (!isLive(sub)) {
          hooks.remove(id);
          return undefined;
        }
        return sub;
      };

      /** The caller's own subscription (same user, same app), or a 404. */
      const ownSub = (rctx: RouteContext, principal: GraphPrincipal): Subscription => {
        const sub = liveSub(rctx.params.id!);
        if (!sub) throw notFound(rctx);
        const m = metaOf(sub);
        if (m.creatorRef !== accountRef(principal.account) || m.applicationId !== principal.clientId) throw notFound(rctx);
        return sub;
      };

      const route = (name: string, method: string, path: string, handler: (rctx: RouteContext) => Promise<Response> | Response) =>
        ctx.route({ name, method, host: GRAPH_HOST, path: `/v1.0${path}`, query: [], headers: ["prefer"], handler });

      route("subscriptions.create", "POST", "/subscriptions", async (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        const prefs = parsePrefer(rctx.request.headers.get("prefer"));
        const body = await readJson(rctx);
        assertKnownFields(body, CREATE_FIELDS, "POST /subscriptions");
        if (body.includeResourceData !== undefined && body.includeResourceData !== false && body.includeResourceData !== null) {
          throw new FakeUnimplementedError({ kind: "body_field", field: "includeResourceData", what: "includeResourceData: true (rich notifications)" });
        }
        const changeType = body.changeType;
        const types = typeof changeType === "string" ? changeType.split(",").map((s) => s.trim()) : [];
        if (types.length === 0 || types.some((t) => !(CHANGE_TYPES as readonly string[]).includes(t))) {
          throw invalid(rctx, "changeType must be a comma-separated list of created, updated and deleted.");
        }
        const notificationUrl = checkUrl(rctx, "notificationUrl", body.notificationUrl);
        const lifecycleUrl = body.lifecycleNotificationUrl === undefined || body.lifecycleNotificationUrl === null ? null : checkUrl(rctx, "lifecycleNotificationUrl", body.lifecycleNotificationUrl);
        if (typeof body.resource !== "string" || body.resource.trim() === "") throw invalid(rctx, "resource is a required property for subscription creation.");
        const resource = body.resource;
        const clientState = body.clientState ?? null;
        if (clientState !== null && (typeof clientState !== "string" || clientState.length > CLIENT_STATE_MAX)) {
          throw invalid(rctx, `clientState must be a string of at most ${CLIENT_STATE_MAX} characters.`);
        }
        const tls = body.latestSupportedTlsVersion ?? "v1_2";
        if (typeof tls !== "string" || !TLS_VERSIONS.includes(tls)) throw invalid(rctx, `latestSupportedTlsVersion must be one of ${TLS_VERSIONS.join(", ")}.`);
        const expiresAtMs = checkExpiry(rctx, body.expirationDateTime);

        const owner = resolveResource(rctx, principal, resource);
        const delegated = accountRef(owner) !== accountRef(principal.account);
        requireGraphScope(ctx, rctx.request, principal, delegated ? READ_OTHER : READ_OWN, {
          code: "ExtensionError",
          message: "Operation: Create; Exception: [Status Code: Forbidden; Reason: Access is denied. Check credentials and try again.]",
        });
        if (!store.canAccess(principal.account, owner, "read")) {
          throw fail(rctx, 403, "ErrorAccessDenied", "Access is denied. Check credentials and try again.");
        }
        const match = { account: owner, route: `${MODULE}/subscriptions.create/${delegated ? "delegated" : "own"}`, caller: rctx.caller };
        const refused = q.check<RefusedParams>(REFUSED_QUIRK, match) ?? q.check<RefusedParams>(REFUSED_QUIRK_ALIAS, match);
        if (refused !== undefined) {
          throw fail(rctx, refused.status, refused.code, `Operation: Create; Exception: [Status Code: ${STATUS_TEXT[refused.status]}]`);
        }

        await validateAll(rctx, [notificationUrl, lifecycleUrl]);
        const meta: SubMeta = {
          resource,
          changeType: types.join(","),
          clientState: clientState as string | null,
          lifecycleUrl,
          tls,
          tenantId: identityOf(ctx.directory, owner).tid,
          applicationId: principal.clientId,
          creatorRef: accountRef(principal.account),
          creatorId: principal.oid,
          immutableIds: prefs.immutableIds,
        };
        const sub = hooks.subscribe({ module: MODULE, owner, resource: eventsKey(owner), address: notificationUrl, expiresAtMs, meta });
        return odata(render(sub), 201);
      });

      route("subscriptions.get", "GET", "/subscriptions/:id", (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        parsePrefer(rctx.request.headers.get("prefer"));
        return odata(render(ownSub(rctx, principal)));
      });

      route("subscriptions.update", "PATCH", "/subscriptions/:id", async (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        parsePrefer(rctx.request.headers.get("prefer"));
        const body = await readJson(rctx);
        assertKnownFields(body, PATCH_FIELDS, "PATCH /subscriptions/{id}");
        const sub = ownSub(rctx, principal);
        if (body.expirationDateTime === undefined && body.notificationUrl === undefined) {
          throw invalid(rctx, "expirationDateTime is a required property for subscription update.");
        }
        const expiresAtMs = body.expirationDateTime === undefined ? undefined : checkExpiry(rctx, body.expirationDateTime);
        const address = body.notificationUrl === undefined ? undefined : checkUrl(rctx, "notificationUrl", body.notificationUrl);
        if (address !== undefined && address !== sub.address) await validateAll(rctx, [address]);
        if (!liveSub(sub.id)) throw notFound(rctx);
        const updated = hooks.update(sub.id, { ...(expiresAtMs !== undefined ? { expiresAtMs } : {}), ...(address !== undefined ? { address } : {}) });
        return odata(render(updated));
      });

      route("subscriptions.delete", "DELETE", "/subscriptions/:id", (rctx) => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        parsePrefer(rctx.request.headers.get("prefer"));
        hooks.remove(ownSub(rctx, principal).id);
        return new Response(null, { status: 204 });
      });

      /** The change notification a write sends one subscription, or null when it doesn't watch that change. */
      const changeNotification = (sub: Subscription, w: GraphCalendarWrite): DeliverySpec | null => {
        const m = metaOf(sub);
        const changeType = w.kind === "create" ? "created" : w.kind === "update" ? "updated" : "deleted";
        if (!m.changeType.split(",").includes(changeType)) return null;
        const ev = (w.after ?? w.before)!;
        const id = m.immutableIds ? ev.immutableId : ev.restId;
        const resource = `Users/${w.owner.subject}/Events/${id}`;
        const item: Record<string, unknown> = {
          subscriptionId: sub.id,
          subscriptionExpirationDateTime: formatTimestamp(sub.expiresAtMs!),
          changeType,
          resource,
          resourceData: {
            "@odata.type": "#Microsoft.Graph.Event",
            "@odata.id": resource,
            ...(w.after ? { "@odata.etag": `W/"${w.after.changeKey}"` } : {}),
            id,
          },
          ...(m.clientState !== null ? { clientState: m.clientState } : {}),
          tenantId: m.tenantId,
        };
        return { url: sub.address, method: "POST", headers: { "content-type": "application/json; charset=utf-8" }, body: JSON.stringify({ value: [item] }) };
      };

      store.onWrite((w) => {
        if (w.kind === "delete" && q.check(NO_DELETES_QUIRK, { account: w.owner, route: `${MODULE}/notifications` }) !== undefined) return;
        hooks.notify(eventsKey(w.owner), (sub) => changeNotification(sub, w), { label: "notifications" });
      });

      ctx.control({
        method: "POST",
        path: "/__fake/graph/subscriptions/lifecycle",
        handler: async ({ json: readBody }) => {
          const body = await readBody();
          const bad = (message: string) => new FakeHttpError(400, { error: "invalid_lifecycle", message });
          if (!isObj(body) || typeof body.id !== "string" || typeof body.event !== "string") throw bad("body is {id, event}");
          if (!LIFECYCLE_EVENTS.includes(body.event)) throw bad(`event is one of ${LIFECYCLE_EVENTS.join(", ")}`);
          const sub = liveSub(body.id);
          if (!sub) throw new FakeHttpError(404, { error: "unknown_subscription", message: `no live Graph subscription ${body.id}` });
          const m = metaOf(sub);
          if (m.lifecycleUrl === null) {
            throw new FakeHttpError(409, { error: "no_lifecycle_url", message: `subscription ${sub.id} has no lifecycleNotificationUrl` });
          }
          const item = {
            subscriptionId: sub.id,
            subscriptionExpirationDateTime: formatTimestamp(sub.expiresAtMs!),
            tenantId: m.tenantId,
            ...(m.clientState !== null ? { clientState: m.clientState } : {}),
            lifecycleEvent: body.event,
          };
          const spec: DeliverySpec = {
            url: m.lifecycleUrl,
            method: "POST",
            headers: { "content-type": "application/json; charset=utf-8" },
            body: JSON.stringify({ value: [item] }),
          };
          // A removed subscription's notice must outlive it; the others die with it.
          const removed = body.event === "subscriptionRemoved";
          if (removed) hooks.remove(sub.id);
          const queued = hooks.enqueue(spec, { label: "lifecycle", ...(removed ? {} : { subscription: sub.id }) });
          return json({ queued: queued.length, removed });
        },
      });
    },
  });
}

/** Graph change-notification subscriptions on Outlook events. Mount after Entra and the Graph calendar. */
export const graphSubscriptions: FakeModule = createGraphSubscriptionsModule();

