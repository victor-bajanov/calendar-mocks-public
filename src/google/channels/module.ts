/**
 * Google Calendar push channels (`www.googleapis.com/calendar/v3`):
 * `calendars/{calendarId}/events/watch` and `channels/stop`, and the
 * notifications a channel delivers: the initial `sync` message when it is
 * created, then an `exists` message after changes to the watched calendar.
 *
 * Built on two shared services, so it needs no hook in the Calendar module:
 * `googleCalendarData(ctx).onChange` hears every write to any calendar
 * (whoever made it: the watcher, another account with access, a seed), and
 * the F2 webhook dispatcher (`webhooks(ctx)`) holds the channels, applies
 * expiry on the fake clock, coalesces, retries and applies the delivery
 * quirks (`webhook_drop`, `webhook_duplicate`, `webhook_delay`; routes
 * `google.channels/channel.sync` and `google.channels/channel.exists`).
 *
 * Channel ids are the client's, kept in the subscription's `meta.channelId`;
 * the dispatcher mints its own subscription id, so a pending notification
 * of a stopped or expired channel never goes out under a new channel that
 * reuses the id.
 * The resource id is one opaque value per watched calendar, kept in a state
 * slot, so every channel on a calendar shares it, as on Google.
 *
 * Addresses: Google takes `https` only. The fake also takes plain `http`
 * to a loopback host, because the system under test is a local server; the
 * `push_https_only` quirk refuses that too.
 */

import { ALPHABETS } from "../../core/ids.ts";
import { isLoopbackHost } from "../../core/control.ts";
import { assertKnownFields, json } from "../../core/errors.ts";
import { defineModule } from "../../core/module.ts";
import { accountRef, type Json } from "../../core/store.ts";
import { quirks } from "../../shared/quirks.ts";
import { webhooks, type DeliverySpec, type Subscription } from "../../shared/webhooks.ts";
import { atLeast, googleCalendarData } from "../calendar/data.ts";
import { apiError, badRequest, invalid, notFound, required } from "../calendar/wire.ts";
import { googleBearer } from "../oauth/bearer.ts";

export const HOST = "www.googleapis.com";
const BASE = "/calendar/v3";

/** A channel's lifetime without `params.ttl`: one week (Google's documented default). */
export const DEFAULT_TTL_S = 604_800;
/**
 * The longest lifetime granted; a longer `ttl` or `expiration` is cut to
 * it. Not documented for Calendar; 30 days is a best guess until a
 * recording pins it.
 */
export const MAX_TTL_S = 2_592_000;

const S = "https://www.googleapis.com/auth/";
const OWNED = `${S}calendar.events.owned`;
/** events.watch and channels.stop take the events.list scopes. */
const READ_SCOPES = [`${S}calendar`, `${S}calendar.readonly`, `${S}calendar.events`, `${S}calendar.events.readonly`, OWNED];

/** Google's channel id alphabet and length. */
const CHANNEL_ID = /^[A-Za-z0-9\-_+/=]{1,64}$/;
const MAX_TOKEN = 256;
const CHANNEL_FIELDS = ["kind", "id", "type", "address", "token", "params", "expiration"];
const STOP_FIELDS = [...CHANNEL_FIELDS, "resourceId", "resourceUri"];

type Obj = Record<string, unknown>;
type State = "sync" | "exists";

interface ChannelsState {
  /** Calendar key to its resource id. */
  resourceIds: Record<string, string>;
}

/** The dispatcher resource key for a calendar's events collection. */
const resourceKey = (calendarKey: string): string => `google.calendar.events:${calendarKey}`;

async function jsonBody(request: Request): Promise<Obj> {
  const text = await request.text();
  let body: unknown = {};
  if (text.trim() !== "") {
    try {
      body = JSON.parse(text) as unknown;
    } catch {
      throw apiError(400, "parseError", "Parse Error");
    }
  }
  if (body === null || typeof body !== "object" || Array.isArray(body)) throw badRequest();
  return body as Obj;
}

const notHttps = (address: string) => apiError(400, "push.webhookUrlNotHttps", `WebHook callback must be HTTPS: ${address}`);
const notUnique = () => apiError(400, "channelIdNotUnique", "Channel id not unique");
const channelNotFound = (id: string) => apiError(404, "notFound", `Channel '${id}' not found`);

/** A positive whole number of ms or seconds, from a string (or, for `expiration`, a number). */
function wholeNumber(v: unknown, numbersToo: boolean): number | null {
  if (typeof v === "string" && /^\d+$/.test(v)) return Number(v);
  if (numbersToo && typeof v === "number" && Number.isSafeInteger(v) && v >= 0) return v;
  return null;
}

export const googleChannels = defineModule({
  name: "google.channels",
  setup(ctx) {
    const data = googleCalendarData(ctx);
    const hooks = webhooks(ctx);
    const bearer = googleBearer(ctx);
    const q = quirks(ctx);
    q.define({
      name: "push_https_only",
      description: "events.watch refuses a plain-http address, loopback included",
      cites: "Google Calendar API push notifications guide (the receiving URL must use HTTPS with a valid SSL certificate)",
    });
    const slot = ctx.state<ChannelsState>("state", { init: () => ({ resourceIds: {} }) });

    const resourceIdOf = (calendarKey: string): string => {
      const ids = slot.get().resourceIds;
      return (ids[calendarKey] ??= ctx.ids.token("google.channels.resource", { length: 27, alphabet: ALPHABETS.base64url }));
    };

    /** This module's channel with client id `channelId`, live or expired. */
    const channel = (channelId: string): Subscription | undefined =>
      hooks.list({ module: ctx.module }).find((s) => s.meta.channelId === channelId);
    const live = (sub: Subscription): boolean => sub.expiresAtMs === null || sub.expiresAtMs > ctx.clock.now();

    /** The push Google sends for `sub` (its message number already bumped by `notify`). */
    const message = (sub: Subscription, state: State): DeliverySpec => {
      const headers: Record<string, string> = { "X-Goog-Channel-ID": String(sub.meta.channelId) };
      if (typeof sub.meta.token === "string") headers["X-Goog-Channel-Token"] = sub.meta.token;
      if (sub.expiresAtMs !== null) headers["X-Goog-Channel-Expiration"] = new Date(sub.expiresAtMs).toUTCString();
      headers["X-Goog-Resource-ID"] = String(sub.meta.resourceId);
      headers["X-Goog-Resource-URI"] = String(sub.meta.resourceUri);
      headers["X-Goog-Resource-State"] = state;
      headers["X-Goog-Message-Number"] = String(sub.sequence);
      return { url: sub.address, method: "POST", headers, body: null };
    };

    data.onChange((change) => {
      hooks.notify(resourceKey(change.calendarKey), (sub) => (sub.module === ctx.module ? message(sub, "exists") : null), {
        label: "channel.exists",
        coalesce: true,
      });
    });

    const watchPath = `${BASE}/calendars/:calendarId/events/watch`;
    const watchWhere = `POST ${HOST}${watchPath}`;

    ctx.route({
      name: "events.watch",
      method: "POST",
      host: HOST,
      path: watchPath,
      handler: async ({ request, params }) => {
        const who = bearer(request, { anyOf: READ_SCOPES });
        const calendarId = params.calendarId!;
        const calendar = data.findCalendar(calendarId, who.account);
        let role = calendar ? data.roleOf(who.account, calendar) : null;
        // A token whose only read scope is calendar.events.owned reaches the caller's own calendars only.
        if (READ_SCOPES.filter((s) => who.scopes.includes(s)).every((s) => s === OWNED) && role !== "owner") role = null;
        if (!calendar || !atLeast(role, "reader")) throw notFound();

        const b = await jsonBody(request);
        assertKnownFields(b, CHANNEL_FIELDS, watchWhere);
        if (b.kind !== undefined && b.kind !== "api#channel") throw invalid(`Invalid kind: ${String(b.kind)}`);
        if (b.id === undefined || b.id === "") throw required("Missing channel id.");
        if (typeof b.id !== "string" || !CHANNEL_ID.test(b.id)) throw invalid("Invalid channel id.");
        const id = b.id;
        if (b.type === undefined) throw required("Missing channel type.");
        if (b.type !== "web_hook" && b.type !== "webhook") throw invalid(`Unsupported channel type: ${String(b.type)}`);
        if (b.address === undefined || b.address === "") throw required("Missing channel address.");
        if (typeof b.address !== "string") throw invalid("Invalid channel address.");
        const address = b.address;
        let url: URL | null = null;
        try {
          url = new URL(address);
        } catch {
          throw notHttps(address);
        }
        if (url.protocol !== "https:") {
          const loopbackHttp = url.protocol === "http:" && isLoopbackHost(url.hostname);
          if (!loopbackHttp) throw notHttps(address);
          if (q.check("push_https_only", { account: who.account, route: `${ctx.module}/events.watch` }) !== undefined) throw notHttps(address);
        }
        if (b.token !== undefined && (typeof b.token !== "string" || b.token.length > MAX_TOKEN)) throw invalid("Invalid channel token.");

        const now = ctx.clock.now();
        let lifetimeMs = DEFAULT_TTL_S * 1000;
        if (b.params !== undefined) {
          if (b.params === null || typeof b.params !== "object" || Array.isArray(b.params)) throw badRequest();
          assertKnownFields(b.params, ["ttl"], `${watchWhere} params`);
          const raw = (b.params as Obj).ttl;
          if (raw !== undefined) {
            const ttl = wholeNumber(raw, false);
            if (ttl === null || ttl < 1) throw invalid(`Invalid ttl value: ${String(raw)}`);
            lifetimeMs = ttl * 1000;
          }
        } else if (b.expiration !== undefined) {
          const at = wholeNumber(b.expiration, true);
          if (at === null || at <= now) throw invalid(`Invalid expiration: ${String(b.expiration)}`);
          lifetimeMs = at - now;
        }
        const expiresAtMs = now + Math.min(lifetimeMs, MAX_TTL_S * 1000);

        const existing = channel(id);
        if (existing) {
          if (live(existing)) throw notUnique();
          hooks.remove(existing.id);
        }
        const resourceId = resourceIdOf(calendar.key);
        const resourceUri = `https://${HOST}${BASE}/calendars/${encodeURIComponent(calendarId)}/events?alt=json`;
        const meta: Record<string, Json> = {
          channelId: id,
          token: typeof b.token === "string" ? b.token : null,
          resourceId,
          resourceUri,
          clientId: who.clientId,
        };
        const resource = resourceKey(calendar.key);
        const sub = hooks.subscribe({ module: ctx.module, owner: who.account, resource, address, expiresAtMs, meta });
        hooks.notify(resource, (s) => (s.id === sub.id ? message(s, "sync") : null), { label: "channel.sync" });

        const out: Obj = { kind: "api#channel", id, resourceId, resourceUri };
        if (typeof b.token === "string") out.token = b.token;
        out.expiration = String(expiresAtMs);
        return json(out);
      },
    });

    const stopPath = `${BASE}/channels/stop`;
    ctx.route({
      name: "channels.stop",
      method: "POST",
      host: HOST,
      path: stopPath,
      handler: async ({ request }) => {
        const who = bearer(request, { anyOf: READ_SCOPES });
        const b = await jsonBody(request);
        assertKnownFields(b, STOP_FIELDS, `POST ${HOST}${stopPath}`);
        if (typeof b.id !== "string" || b.id === "") throw required("Missing channel id.");
        if (typeof b.resourceId !== "string" || b.resourceId === "") throw required("Missing resource id.");
        const sub = channel(b.id);
        // Only the account and OAuth client that armed a live channel can stop it.
        if (
          sub === undefined ||
          !live(sub) ||
          sub.meta.resourceId !== b.resourceId ||
          sub.owner !== accountRef(who.account) ||
          sub.meta.clientId !== who.clientId
        ) {
          throw channelNotFound(b.id);
        }
        hooks.remove(sub.id);
        return new Response(null, { status: 204 });
      },
    });
  },
});
