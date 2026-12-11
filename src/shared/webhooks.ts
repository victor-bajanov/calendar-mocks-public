/**
 * The webhook dispatcher: a provider-neutral registry of push subscriptions
 * (Google channels, Graph subscriptions) and the queue that delivers their
 * notifications to the system under test.
 *
 * A module maps its provider's resource onto the neutral form: an id, the
 * owning account (as an `accountRef`), a resource key it notifies on (e.g.
 * a calendar), the delivery address, an expiry on the fake clock, and a
 * `meta` bag for everything provider-specific (channel token and resource
 * id, `clientState`, lifecycle URL). On a change it calls `notify(resource,
 * build)`; `build` turns each live subscription into the HTTP request its
 * provider would send (headers only for Google, a JSON body for Graph).
 *
 * Delivery goes through `ctx.outbound` (so it is journaled as outbound and
 * goes wherever the host lets it) after a delay on a real timer, independent
 * of the fake clock (default 100 ms): a clock jump neither fires nor holds
 * back deliveries. A 2xx is delivered; a 5xx, 429 or transport failure is
 * retried up to `maxAttempts`; any other status fails at once. A delivery
 * whose subscription was removed or expired by then is skipped.
 * `POST /__fake/webhooks/flush` delivers everything now, including what the
 * deliveries themselves cause, and answers with the outcome.
 *
 * Quirks (scoped by the subscription's owner, and by route as
 * `<module>/<label>`): `webhook_drop`, `webhook_duplicate`,
 * `webhook_delay {ms}`, `webhook_reorder` (newest first: queued ahead of
 * every pending delivery and sent at once, unless `webhook_delay` applies)
 * and `webhook_burst {size, maxHoldMs?}` (held back, then released
 * together, at once, when `size` deliveries of one subscription are held).
 * A held delivery never waits forever: it goes out at `maxHoldMs` (real ms,
 * default 30 s) whatever happens, and at once when the burst no longer
 * applies (a later delivery of its subscription that the burst doesn't
 * match, no live burst activation left, or a load with none active). A
 * flush delivers held deliveries too; a load with a burst still active
 * holds them again for up to `maxHoldMs`.
 *
 * Subscriptions and pending deliveries live in a state slot, so snapshots
 * carry them and a load re-arms the timers. A delivery in flight when a
 * load happens (a seed rollback, a snapshot import) is pending again in the
 * loaded state and goes out again: at-least-once, as both providers
 * document their own delivery. The record of finished
 * deliveries and the delivery settings are run state outside the store (the
 * settings survive reset; the record doesn't). Shared per fake.
 */

import { FakeHttpError, json } from "../core/errors.ts";
import type { ModuleContext } from "../core/module.ts";
import { accountRef, type Account, type Json } from "../core/store.ts";
import { quirks, type QuirkMatchContext, type Quirks } from "./quirks.ts";

export interface Subscription {
  id: string;
  /** The module that created it. */
  module: string;
  /** The owning account's `accountRef`, or null. */
  owner: string | null;
  /** The key `notify` matches, chosen by the module (e.g. a calendar). */
  resource: string;
  /** Where notifications go. */
  address: string;
  /** Expiry on the fake clock, epoch ms; null = never. */
  expiresAtMs: number | null;
  createdAtMs: number;
  /** Notifications built for it so far (Google's message number). */
  sequence: number;
  /** Provider-specific fields. */
  meta: Record<string, Json>;
}

export interface SubscriptionInput {
  /** A client-chosen id (Google channel id); minted when absent. */
  id?: string;
  module: string;
  owner?: Account | string | null;
  resource: string;
  address: string;
  expiresAtMs?: number | null;
  meta?: Record<string, Json>;
}

export interface SubscriptionPatch {
  address?: string;
  expiresAtMs?: number | null;
  meta?: Record<string, Json>;
}

/** An HTTP request in plain, storable form. */
export interface DeliverySpec {
  url: string;
  /** Default POST. */
  method?: string;
  headers?: Record<string, string>;
  body?: string | null;
}

export type DeliveryState = "pending" | "inflight" | "delivered" | "failed" | "skipped" | "dropped";

export interface Delivery {
  id: string;
  subscription: string | null;
  label: string | null;
  spec: DeliverySpec;
  state: DeliveryState;
  attempts: number;
  delayMs: number;
  /** May be merged into by a later coalescing `notify`. */
  coalesce: boolean;
  /** Held back by `webhook_burst` until enough of its subscription's are waiting (its timer is the hold ceiling). */
  held?: boolean;
  enqueuedAtMs: number;
  finishedAtMs: number | null;
  lastStatus: number | null;
  lastError: string | null;
}

export interface DispatcherConfig {
  /** Delay before a first attempt, real ms. Default 100. */
  delayMs: number;
  /** Attempts before a retryable failure is final. Default 3. */
  maxAttempts: number;
  /** Delay before a retry, real ms. Default 500. */
  retryDelayMs: number;
}

export interface FlushResult {
  /** Attempts made during the flush. */
  attempted: number;
  delivered: number;
  failed: number;
  skipped: number;
  /** Still pending afterwards (only when the flush hit its attempt cap). */
  pending: number;
}

export interface NotifyOptions {
  /** Route label, for the journal and quirk scopes. */
  label?: string;
  /** Skip a subscription that already has a coalescible delivery pending (Google). */
  coalesce?: boolean;
}

export interface EnqueueOptions {
  subscription?: string | null;
  label?: string;
  /** Overrides the configured delay. */
  delayMs?: number;
}

export interface WebhookDispatcher {
  subscribe(input: SubscriptionInput): Subscription;
  get(id: string): Subscription | undefined;
  list(filter?: { resource?: string; owner?: Account | string; module?: string; live?: boolean }): Subscription[];
  update(id: string, patch: SubscriptionPatch): Subscription;
  remove(id: string): boolean;
  /** Queues one notification per live subscription on `resource`; `build` may decline one with null. */
  notify(resource: string, build: (sub: Subscription) => DeliverySpec | null, options?: NotifyOptions): Delivery[];
  /** Queues one delivery outside `notify` (a sync message, a lifecycle event). */
  enqueue(spec: DeliverySpec, options?: EnqueueOptions): Delivery[];
  flush(): Promise<FlushResult>;
  configure(config: Partial<DispatcherConfig>): DispatcherConfig;
  config(): DispatcherConfig;
  pending(): Delivery[];
  /** Finished deliveries (delivered, failed, skipped, dropped), oldest first. */
  deliveries(): Delivery[];
}

interface DispatcherState {
  subscriptions: Subscription[];
  pending: Delivery[];
}

const DEFAULTS: DispatcherConfig = { delayMs: 100, maxAttempts: 3, retryDelayMs: 500 };
/** How long `webhook_burst` holds a delivery at most (real ms) when its params don't say. */
export const BURST_MAX_HOLD_MS = 30_000;
/** A flush stops after this many attempts (a delivery storm the receiver keeps feeding). */
const FLUSH_ATTEMPT_CAP = 1000;

function nonNegativeInt(name: string, v: unknown): number {
  if (typeof v !== "number" || !Number.isInteger(v) || v < 0) throw new Error(`${name} must be a non-negative integer`);
  return v;
}

function defineDeliveryQuirks(q: Quirks): void {
  q.define({
    name: "webhook_drop",
    description: "notifications are lost: never sent",
    cites:
      "Google Calendar API push notifications guide (notifications are not 100% reliable; a small share is dropped); " +
      "Microsoft Graph change notifications via webhooks (undelivered notifications are dropped after retries)",
  });
  q.define({
    name: "webhook_duplicate",
    description: "each notification is sent twice",
    cites:
      "Google Calendar API push notifications guide (handle repeated messages; X-Goog-Message-Number); " +
      "Microsoft Graph change notifications via webhooks (a notification can be delivered more than once)",
  });
  q.define({
    name: "webhook_delay",
    description: "notifications go out after {ms} instead of the configured delay",
    cites:
      "Google Calendar API push notifications guide (delivery is not immediate); " +
      "Microsoft Graph change notifications via webhooks (delivery latency and retry back-off)",
    params: (raw) => {
      if (raw === null || typeof raw !== "object" || Array.isArray(raw) || Object.keys(raw).some((k) => k !== "ms")) {
        throw new Error("params are {ms}");
      }
      return { ms: nonNegativeInt("ms", (raw as { ms?: unknown }).ms) };
    },
  });
  q.define({
    name: "webhook_reorder",
    description: "notifications arrive out of order: each one goes out ahead of every notification still pending (newest first)",
    cites:
      "Google Calendar API push notifications guide (message numbers are not guaranteed to arrive in order); " +
      "Microsoft Graph change notifications via webhooks (notifications are not guaranteed to arrive in the order the changes happened)",
  });
  q.define({
    name: "webhook_burst",
    description: "notifications are held back and arrive together: released at once when {size} are waiting",
    cites:
      "Google Calendar API push notifications guide (a run of changes produces a run of notifications at once); " +
      "Microsoft Graph change notifications via webhooks (notifications are batched and can arrive several at a time)",
    params: (raw) => {
      if (raw === null || typeof raw !== "object" || Array.isArray(raw) || Object.keys(raw).some((k) => k !== "size" && k !== "maxHoldMs")) {
        throw new Error("params are {size, maxHoldMs?}");
      }
      const { size, maxHoldMs = BURST_MAX_HOLD_MS } = raw as { size?: unknown; maxHoldMs?: unknown };
      if (typeof size !== "number" || !Number.isInteger(size) || size < 2) throw new Error("size must be an integer of at least 2");
      if (typeof maxHoldMs !== "number" || !Number.isInteger(maxHoldMs) || maxHoldMs < 1) throw new Error("maxHoldMs must be a positive integer");
      return { size, maxHoldMs };
    },
  });
}

function createDispatcher(ctx: ModuleContext): WebhookDispatcher {
  const q = quirks(ctx);
  defineDeliveryQuirks(q);
  const slot = ctx.state<DispatcherState>("state", { init: () => ({ subscriptions: [], pending: [] }) });
  let config: DispatcherConfig = { ...DEFAULTS };
  let finished: Delivery[] = [];
  const timers = new Map<string, ReturnType<typeof setTimeout>>();
  const inflight = new Map<string, Promise<void>>();
  /** Bumped by reset and load, so work started before can't write into the new state. */
  let generation = 0;
  /** Attempts started, ever (flush measures its own by difference). */
  let attemptsMade = 0;

  const ref = (owner: Account | string | null | undefined): string | null =>
    owner === undefined || owner === null ? null : typeof owner === "string" ? owner : accountRef(owner);
  const isLive = (s: Subscription): boolean => s.expiresAtMs === null || s.expiresAtMs > ctx.clock.now();
  const findSub = (id: string | null): Subscription | undefined =>
    id === null ? undefined : slot.get().subscriptions.find((s) => s.id === id);
  const findPending = (id: string): Delivery | undefined => slot.get().pending.find((d) => d.id === id);

  const cancelTimer = (id: string): void => {
    const t = timers.get(id);
    if (t !== undefined) clearTimeout(t);
    timers.delete(id);
  };

  const cancelAll = (): void => {
    for (const t of timers.values()) clearTimeout(t);
    timers.clear();
    inflight.clear();
    generation++;
  };

  /** Whether any `webhook_burst` activation can still apply. */
  const burstLive = (): boolean => q.active().some((a) => a.name === "webhook_burst" && a.remaining !== 0);

  /** Sends held deliveries at once. */
  const release = (held: Delivery[]): void => {
    for (const d of held) {
      delete d.held;
      d.delayMs = 0;
      arm(d.id, 0);
    }
  };

  const finish = (d: Delivery, state: DeliveryState): void => {
    d.state = state;
    d.finishedAtMs = ctx.clock.now();
    const pending = slot.get().pending;
    const i = pending.indexOf(d);
    if (i >= 0) pending.splice(i, 1);
    finished.push(structuredClone(d));
  };

  const arm = (id: string, delayMs: number): void => {
    cancelTimer(id);
    const t = setTimeout(() => {
      timers.delete(id);
      void attempt(id);
    }, delayMs);
    (t as { unref?: () => void }).unref?.();
    timers.set(id, t);
  };

  /** One attempt at a pending delivery. Resolves when it settles; never rejects. */
  const attempt = (id: string): Promise<void> => {
    const running = inflight.get(id);
    if (running) return running;
    const d = findPending(id);
    if (!d || d.state !== "pending") return Promise.resolve();
    delete d.held;
    cancelTimer(id);
    if (d.subscription !== null) {
      const sub = findSub(d.subscription);
      if (!sub || !isLive(sub)) {
        finish(d, "skipped");
        return Promise.resolve();
      }
    }
    d.state = "inflight";
    d.attempts++;
    attemptsMade++;
    const gen = generation;
    const run = (async () => {
      let status: number | null = null;
      let error: string | null = null;
      try {
        const res = await ctx.outbound(
          new Request(d.spec.url, {
            method: d.spec.method ?? "POST",
            headers: d.spec.headers ?? {},
            ...(d.spec.body === undefined || d.spec.body === null ? {} : { body: d.spec.body }),
          }),
          d.label === null ? {} : { label: d.label },
        );
        status = res.status;
        await res.body?.cancel();
      } catch (err) {
        error = err instanceof Error ? err.message : String(err);
      }
      inflight.delete(id);
      if (gen !== generation) return;
      d.lastStatus = status;
      d.lastError = error;
      if (status !== null && status >= 200 && status < 300) {
        finish(d, "delivered");
      } else if ((status === null || status >= 500 || status === 429) && d.attempts < config.maxAttempts) {
        d.state = "pending";
        arm(id, config.retryDelayMs);
      } else {
        finish(d, "failed");
      }
    })();
    inflight.set(id, run);
    return run;
  };

  const queue = (subscription: Subscription | null, spec: DeliverySpec, label: string | null, coalesce: boolean, delayMs?: number): Delivery[] => {
    const owner = subscription?.owner ? ctx.directory.findByRef(subscription.owner) : undefined;
    const match: QuirkMatchContext = {
      account: owner ?? null,
      route: label === null ? null : `${subscription?.module ?? ctx.module}/${label}`,
    };
    const make = (): Delivery => ({
      id: ctx.ids.uuid("webhooks.delivery"),
      subscription: subscription?.id ?? null,
      label,
      spec: structuredClone(spec),
      state: "pending",
      attempts: 0,
      delayMs: 0,
      coalesce,
      enqueuedAtMs: ctx.clock.now(),
      finishedAtMs: null,
      lastStatus: null,
      lastError: null,
    });
    if (q.check("webhook_drop", match) !== undefined) {
      const d = make();
      finish(d, "dropped");
      return [];
    }
    const delayed = q.check<{ ms: number }>("webhook_delay", match);
    const copies = q.check("webhook_duplicate", match) !== undefined ? 2 : 1;
    const reorder = q.check("webhook_reorder", match) !== undefined;
    const burst = q.check<{ size: number; maxHoldMs: number }>("webhook_burst", match);
    const pending = slot.get().pending;
    const group = subscription?.id ?? null;
    // Held deliveries the burst no longer applies to go out now: every one
    // when no burst activation is live, else this subscription's when this
    // delivery isn't burst any more.
    if (!burstLive()) release(pending.filter((d) => d.held));
    else if (!burst) release(pending.filter((d) => d.held && d.subscription === group));
    const made: Delivery[] = [];
    for (let i = 0; i < copies; i++) {
      const d = make();
      d.delayMs = burst ? burst.maxHoldMs : (delayed?.ms ?? (reorder ? 0 : (delayMs ?? config.delayMs)));
      if (burst) d.held = true;
      made.push(d);
    }
    if (reorder) pending.unshift(...made);
    else pending.push(...made);
    for (const d of made) arm(d.id, d.delayMs);
    if (burst) {
      const held = pending.filter((d) => d.held && d.subscription === group);
      if (held.length >= burst.size) release(held);
    }
    return made.map((d) => structuredClone(d));
  };

  const dispatcher: WebhookDispatcher = {
    subscribe(input) {
      const subs = slot.get().subscriptions;
      const id = input.id ?? ctx.ids.uuid("webhooks.subscription");
      if (subs.some((s) => s.id === id)) throw new Error(`subscription ${id} already exists`);
      const sub: Subscription = {
        id,
        module: input.module,
        owner: ref(input.owner),
        resource: input.resource,
        address: input.address,
        expiresAtMs: input.expiresAtMs ?? null,
        createdAtMs: ctx.clock.now(),
        sequence: 0,
        meta: structuredClone(input.meta ?? {}),
      };
      subs.push(sub);
      return structuredClone(sub);
    },

    get(id) {
      const s = findSub(id);
      return s && structuredClone(s);
    },

    list(filter = {}) {
      const owner = filter.owner === undefined ? undefined : ref(filter.owner);
      return slot
        .get()
        .subscriptions.filter(
          (s) =>
            (filter.resource === undefined || s.resource === filter.resource) &&
            (owner === undefined || s.owner === owner) &&
            (filter.module === undefined || s.module === filter.module) &&
            (filter.live !== true || isLive(s)),
        )
        .map((s) => structuredClone(s));
    },

    update(id, patch) {
      const s = findSub(id);
      if (!s) throw new Error(`unknown subscription ${id}`);
      if (patch.address !== undefined) s.address = patch.address;
      if (patch.expiresAtMs !== undefined) s.expiresAtMs = patch.expiresAtMs;
      if (patch.meta !== undefined) s.meta = structuredClone(patch.meta);
      return structuredClone(s);
    },

    remove(id) {
      const subs = slot.get().subscriptions;
      const i = subs.findIndex((s) => s.id === id);
      if (i < 0) return false;
      subs.splice(i, 1);
      return true;
    },

    notify(resource, build, options = {}) {
      const label = options.label ?? null;
      const coalesce = options.coalesce === true;
      const out: Delivery[] = [];
      for (const sub of slot.get().subscriptions) {
        if (sub.resource !== resource || !isLive(sub)) continue;
        if (coalesce && slot.get().pending.some((d) => d.subscription === sub.id && d.state === "pending" && d.coalesce)) continue;
        sub.sequence++;
        const spec = build(structuredClone(sub));
        if (spec === null) {
          sub.sequence--;
          continue;
        }
        out.push(...queue(sub, spec, label, coalesce));
      }
      return out;
    },

    enqueue(spec, options = {}) {
      const sub = options.subscription ? findSub(options.subscription) : undefined;
      if (options.subscription && !sub) throw new Error(`unknown subscription ${options.subscription}`);
      if (options.delayMs !== undefined) nonNegativeInt("delayMs", options.delayMs);
      return queue(sub ?? null, spec, options.label ?? null, false, options.delayMs);
    },

    async flush() {
      const result: FlushResult = { attempted: 0, delivered: 0, failed: 0, skipped: 0, pending: 0 };
      const before = finished.length;
      const startedAt = attemptsMade;
      while (attemptsMade - startedAt < FLUSH_ATTEMPT_CAP) {
        const next = slot.get().pending.find((d) => d.state === "pending");
        if (!next) {
          if (inflight.size === 0) break;
          await Promise.all([...inflight.values()]);
          continue;
        }
        await attempt(next.id);
      }
      result.attempted = attemptsMade - startedAt;
      for (const d of finished.slice(before)) {
        if (d.state === "delivered") result.delivered++;
        else if (d.state === "failed") result.failed++;
        else if (d.state === "skipped") result.skipped++;
      }
      result.pending = slot.get().pending.length;
      return result;
    },

    configure(patch) {
      const next = { ...config };
      for (const [k, v] of Object.entries(patch)) {
        if (!(k in DEFAULTS)) throw new Error(`unknown dispatcher setting ${JSON.stringify(k)}`);
        next[k as keyof DispatcherConfig] = nonNegativeInt(k, v);
      }
      if (next.maxAttempts < 1) throw new Error("maxAttempts must be at least 1");
      config = next;
      return { ...config };
    },

    config() {
      return { ...config };
    },

    pending() {
      return structuredClone(slot.get().pending);
    },

    deliveries() {
      return structuredClone(finished);
    },
  };

  ctx.onReset(() => {
    cancelAll();
    finished = [];
  });
  ctx.onLoad(() => {
    cancelAll();
    const live = burstLive();
    for (const d of slot.get().pending) {
      d.state = "pending";
      if (d.held && !live) release([d]);
      else arm(d.id, d.delayMs);
    }
  });
  ctx.outbox("webhooks", () => dispatcher.deliveries());
  ctx.control({
    method: "GET",
    path: "/__fake/webhooks",
    handler: () =>
      json({ subscriptions: dispatcher.list(), pending: dispatcher.pending(), deliveries: dispatcher.deliveries(), config: dispatcher.config() }),
  });
  ctx.control({ method: "POST", path: "/__fake/webhooks/flush", handler: async () => json(await dispatcher.flush()) });
  ctx.control({
    method: "PUT",
    path: "/__fake/webhooks/config",
    handler: async ({ json: body }) => {
      const b = await body();
      if (b === null || typeof b !== "object" || Array.isArray(b)) {
        throw new FakeHttpError(400, { error: "invalid_config", message: "body is {delayMs?, maxAttempts?, retryDelayMs?}" });
      }
      try {
        return json(dispatcher.configure(b as Partial<DispatcherConfig>));
      } catch (err) {
        throw new FakeHttpError(400, { error: "invalid_config", message: err instanceof Error ? err.message : String(err) });
      }
    },
  });
  return dispatcher;
}

/** The fake's webhook dispatcher (one per fake). */
export function webhooks(ctx: ModuleContext): WebhookDispatcher {
  return ctx.shared("webhooks", createDispatcher);
}
