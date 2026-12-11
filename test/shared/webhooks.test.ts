import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import { createFake, defineModule, quirks, webhooks, type Fake, type FetchLike, type Quirks, type WebhookDispatcher } from "../../src/index.ts";

const HOOK = "http://127.0.0.1:9999/hook";

interface World {
  fake: Fake;
  hooks: WebhookDispatcher;
  q: Quirks;
  received: { url: string; headers: Record<string, string>; body: string }[];
  respond: { status: number; throws?: boolean };
}

function world(onReceive?: (w: World) => void): World {
  let hooks!: WebhookDispatcher;
  let q!: Quirks;
  const mod = defineModule({
    name: "cal",
    setup(ctx) {
      hooks = webhooks(ctx);
      q = quirks(ctx);
    },
  });
  const w = { received: [], respond: { status: 200 } } as unknown as World;
  const outbound: FetchLike = async (input, init) => {
    const req = new Request(input, init);
    w.received.push({ url: req.url, headers: Object.fromEntries(req.headers), body: await req.text() });
    onReceive?.(w);
    if (w.respond.throws) throw new Error("connection refused");
    return new Response(null, { status: w.respond.status });
  };
  w.fake = createFake({ seed: "s", clock: { startAt: "2026-01-06T10:00:00Z" }, modules: [mod], outbound });
  w.hooks = hooks;
  w.q = q;
  return w;
}

function seedAccount(fake: Fake, address = "a@example.test") {
  return fake.store.directory.addAccount({ provider: "google", address });
}

const ping = (sub: { id: string; sequence: number; meta: Record<string, unknown> }) => ({
  url: HOOK,
  method: "POST",
  headers: { "x-channel": sub.id, "x-seq": String(sub.sequence), "content-type": "application/json" },
  body: JSON.stringify({ token: sub.meta.token ?? null }),
});

beforeEach(() => {
  vi.useFakeTimers();
});
afterEach(() => {
  vi.useRealTimers();
});

describe("webhook subscriptions", () => {
  it("registers, lists, renews and removes subscriptions in a neutral form", () => {
    const { fake, hooks } = world();
    const a = seedAccount(fake);
    const sub = hooks.subscribe({ module: "cal", owner: a, resource: "cal:primary", address: HOOK, expiresAtMs: Date.parse("2026-01-07T10:00:00Z"), meta: { token: "t1" } });
    expect(sub).toMatchObject({ module: "cal", owner: `google:${a.subject}`, resource: "cal:primary", address: HOOK, sequence: 0, meta: { token: "t1" } });
    expect(hooks.get(sub.id)).toEqual(sub);
    expect(hooks.list({ resource: "cal:primary" })).toHaveLength(1);
    expect(hooks.list({ resource: "other" })).toHaveLength(0);
    const renewed = hooks.update(sub.id, { expiresAtMs: Date.parse("2026-01-08T10:00:00Z") });
    expect(renewed.expiresAtMs).toBe(Date.parse("2026-01-08T10:00:00Z"));
    expect(hooks.remove(sub.id)).toBe(true);
    expect(hooks.remove(sub.id)).toBe(false);
    expect(hooks.get(sub.id)).toBeUndefined();
  });

  it("keeps a client-chosen id unique", () => {
    const { hooks } = world();
    hooks.subscribe({ id: "chan-1", module: "cal", resource: "r", address: HOOK });
    expect(() => hooks.subscribe({ id: "chan-1", module: "cal", resource: "r", address: HOOK })).toThrow(/already/);
  });

  it("follows its owner through a rename (owner is a ref, not an address)", () => {
    const { fake, hooks } = world();
    const a = seedAccount(fake);
    hooks.subscribe({ module: "cal", owner: a, resource: "r", address: HOOK });
    fake.store.directory.renameAccount(a.key, "renamed@example.test");
    expect(hooks.list({ owner: fake.store.directory.findAccount("google", "renamed@example.test")! })).toHaveLength(1);
  });

  it("counts a subscription live until its expiry on the fake clock", () => {
    const { fake, hooks } = world();
    hooks.subscribe({ module: "cal", resource: "r", address: HOOK, expiresAtMs: fake.clock.now() + 60_000 });
    expect(hooks.list({ live: true })).toHaveLength(1);
    fake.clock.advance(60_000);
    expect(hooks.list({ live: true })).toHaveLength(0);
    expect(hooks.list()).toHaveLength(1);
  });
});

describe("webhook delivery", () => {
  it("delivers to every live subscription on the resource after the default 100 ms, through ctx.outbound", async () => {
    const w = world();
    const s1 = w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK, meta: { token: "t1" } });
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK, expiresAtMs: w.fake.clock.now() - 1 });
    w.hooks.subscribe({ module: "cal", resource: "elsewhere", address: HOOK });
    const queued = w.hooks.notify("r", ping, { label: "events.changed" });
    expect(queued).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(99);
    expect(w.received).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(1);
    expect(w.received).toEqual([{ url: HOOK, headers: expect.objectContaining({ "x-channel": s1.id, "x-seq": "1" }), body: '{"token":"t1"}' }]);
    const journal = w.fake.journal.query({ direction: "outbound" });
    expect(journal).toHaveLength(1);
    expect(journal[0]).toMatchObject({ module: "webhooks", route: "events.changed", status: 200 });
    expect(w.hooks.deliveries()).toEqual([expect.objectContaining({ subscription: s1.id, state: "delivered", attempts: 1, lastStatus: 200 })]);
    expect(w.hooks.pending()).toEqual([]);
  });

  it("numbers deliveries per subscription and skips a subscription the builder declines", async () => {
    const w = world();
    const s = w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.notify("r", ping);
    w.hooks.notify("r", () => null);
    w.hooks.notify("r", ping);
    await w.hooks.flush();
    expect(w.received.map((r) => r.headers["x-seq"])).toEqual(["1", "2"]);
    expect(w.hooks.get(s.id)?.sequence).toBe(2);
  });

  it("coalesces a notification into one still pending for the same subscription, when asked", async () => {
    const w = world();
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.notify("r", ping, { coalesce: true });
    expect(w.hooks.notify("r", ping, { coalesce: true })).toHaveLength(0);
    w.hooks.notify("r", ping);
    await w.hooks.flush();
    expect(w.received).toHaveLength(2);
  });

  it("enqueues one-off deliveries (handshake follow-ups, sync messages), with their own delay", async () => {
    const w = world();
    const s = w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.enqueue({ url: HOOK, method: "POST", headers: {}, body: "sync" }, { subscription: s.id, label: "sync", delayMs: 0 });
    await vi.advanceTimersByTimeAsync(0);
    expect(w.received.map((r) => r.body)).toEqual(["sync"]);
  });

  it("flushes everything now, including what a delivery caused, and reports the outcome", async () => {
    let first = true;
    const w = world((self) => {
      if (first) {
        first = false;
        self.hooks.notify("r", ping);
      }
    });
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.configure({ delayMs: 60_000 });
    w.hooks.notify("r", ping);
    const result = await w.hooks.flush();
    expect(w.received).toHaveLength(2);
    expect(result).toMatchObject({ delivered: 2, failed: 0, skipped: 0, pending: 0 });
    await vi.advanceTimersByTimeAsync(120_000);
    expect(w.received).toHaveLength(2);
  });

  it("retries a 5xx, 429 or transport failure up to maxAttempts, then fails; a 4xx fails at once", async () => {
    const w = world();
    w.hooks.configure({ maxAttempts: 3, retryDelayMs: 1000 });
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.respond.status = 503;
    w.hooks.notify("r", ping);
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(1000);
    expect(w.received).toHaveLength(2);
    w.respond.throws = true;
    await vi.advanceTimersByTimeAsync(1000);
    expect(w.received).toHaveLength(3);
    await vi.advanceTimersByTimeAsync(10_000);
    expect(w.received).toHaveLength(3);
    expect(w.hooks.deliveries()[0]).toMatchObject({ state: "failed", attempts: 3, lastError: "connection refused" });
    expect(w.fake.journal.query({ fault: true })).toHaveLength(1);

    w.respond.throws = false;
    w.respond.status = 410;
    w.hooks.notify("r", ping);
    const result = await w.hooks.flush();
    expect(result).toMatchObject({ failed: 1 });
    expect(w.hooks.deliveries()[1]).toMatchObject({ state: "failed", attempts: 1, lastStatus: 410 });

    w.respond.status = 429;
    w.hooks.notify("r", ping);
    expect(await w.hooks.flush()).toMatchObject({ failed: 1, attempted: 3 });
  });

  it("skips a delivery whose subscription was removed or expired before it went out", async () => {
    const w = world();
    const s = w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK, expiresAtMs: w.fake.clock.now() + 1000 });
    const s2 = w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.notify("r", ping);
    w.hooks.remove(s2.id);
    w.fake.clock.advance(5000);
    const result = await w.hooks.flush();
    expect(w.received).toHaveLength(0);
    expect(result).toMatchObject({ skipped: 2 });
    expect(w.hooks.deliveries().map((d) => [d.subscription, d.state])).toEqual([
      [s.id, "skipped"],
      [s2.id, "skipped"],
    ]);
  });

  it("drops, duplicates and delays deliveries through quirks scoped by account", async () => {
    const w = world();
    const a = seedAccount(w.fake, "a@example.test");
    const b = seedAccount(w.fake, "b@example.test");
    w.hooks.subscribe({ module: "cal", owner: a, resource: "ra", address: HOOK, meta: { token: "a" } });
    w.hooks.subscribe({ module: "cal", owner: b, resource: "rb", address: HOOK, meta: { token: "b" } });

    w.q.set({ quirks: [{ name: "webhook_drop", scope: { accounts: ["a@example.test"] } }] });
    w.hooks.notify("ra", ping);
    w.hooks.notify("rb", ping);
    await w.hooks.flush();
    expect(w.received.map((r) => r.body)).toEqual(['{"token":"b"}']);
    expect(w.hooks.deliveries()[0]).toMatchObject({ state: "dropped", attempts: 0 });

    w.received.length = 0;
    w.q.set({ quirks: [{ name: "webhook_duplicate" }] });
    w.hooks.notify("ra", ping);
    await w.hooks.flush();
    expect(w.received).toHaveLength(2);

    w.received.length = 0;
    w.q.set({ quirks: [{ name: "webhook_delay", params: { ms: 5000 } }] });
    w.hooks.notify("ra", ping);
    await vi.advanceTimersByTimeAsync(4999);
    expect(w.received).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(1);
    expect(w.received).toHaveLength(1);
    expect(() => w.q.set({ quirks: [{ name: "webhook_delay", params: { ms: -1 } }] })).toThrow(/ms/);
  });

  it("webhook_reorder: a notification queued under it overtakes every one still pending (newest first)", async () => {
    const w = world();
    const body = (n: string) => ({ url: HOOK, body: n });
    w.hooks.enqueue(body("1"));
    w.q.set({ quirks: [{ name: "webhook_reorder" }] });
    w.hooks.enqueue(body("2"));
    w.hooks.enqueue(body("3"));
    expect(w.hooks.pending().map((d) => d.spec.body)).toEqual(["3", "2", "1"]);
    await w.hooks.flush();
    expect(w.received.map((r) => r.body)).toEqual(["3", "2", "1"]);

    // On timers too: sent at once, ahead of the one still waiting its delay.
    w.received.length = 0;
    w.q.set({});
    w.hooks.enqueue(body("4"));
    w.q.set({ quirks: [{ name: "webhook_reorder" }] });
    w.hooks.enqueue(body("5"));
    await vi.advanceTimersByTimeAsync(0);
    expect(w.received.map((r) => r.body)).toEqual(["5"]);
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received.map((r) => r.body)).toEqual(["5", "4"]);
  });

  it("webhook_reorder takes webhook_delay's delay when both apply", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_reorder" }, { name: "webhook_delay", params: { ms: 300 } }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    await vi.advanceTimersByTimeAsync(299);
    expect(w.received).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(1);
    expect(w.received).toHaveLength(1);
  });

  it("webhook_burst {size}: holds notifications back and releases them together once size are waiting", async () => {
    const w = world();
    const a = seedAccount(w.fake, "a@example.test");
    w.hooks.subscribe({ module: "cal", owner: a, resource: "ra", address: HOOK, meta: { token: "a" } });
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3 } }] });
    w.hooks.notify("ra", ping);
    w.hooks.notify("ra", ping);
    await vi.advanceTimersByTimeAsync(10_000);
    expect(w.received).toHaveLength(0);
    expect(w.hooks.pending().map((d) => d.held)).toEqual([true, true]);
    w.hooks.notify("ra", ping);
    expect(w.hooks.pending().map((d) => d.held ?? false)).toEqual([false, false, false]);
    await vi.advanceTimersByTimeAsync(0);
    expect(w.received.map((r) => r.headers["x-seq"])).toEqual(["1", "2", "3"]);
  });

  it("webhook_burst: a flush still delivers held notifications, and a snapshot load keeps them held", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 2 } }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    const dump = w.fake.store.dump();
    w.fake.reset();
    w.fake.store.load(dump);
    await vi.advanceTimersByTimeAsync(10_000);
    expect(w.received).toHaveLength(0);
    expect(w.hooks.pending()).toMatchObject([{ held: true }]);
    w.hooks.enqueue({ url: HOOK, body: "2" });
    await vi.advanceTimersByTimeAsync(0);
    expect(w.received.map((r) => r.body)).toEqual(["1", "2"]);

    w.received.length = 0;
    w.hooks.enqueue({ url: HOOK, body: "3" });
    expect(await w.hooks.flush()).toMatchObject({ delivered: 1, pending: 0 });
    expect(w.received.map((r) => r.body)).toEqual(["3"]);
    expect(w.hooks.deliveries().at(-1)).toMatchObject({ state: "delivered" });
    expect(w.hooks.deliveries().at(-1)!.held).toBeUndefined();
  });

  it("webhook_burst refuses a size under 2", () => {
    const w = world();
    for (const params of [undefined, {}, { size: 1 }, { size: 2.5 }, { size: 3, other: 1 }]) {
      expect(() => w.q.set({ quirks: [{ name: "webhook_burst", params }] }), JSON.stringify(params)).toThrow(/size/);
    }
    for (const maxHoldMs of [0, -1, 1.5, "1000"]) {
      expect(() => w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 2, maxHoldMs } }] }), String(maxHoldMs)).toThrow(/maxHoldMs/);
    }
  });

  it("webhook_burst never holds forever: a burst that never reaches size goes out at maxHoldMs", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 5, maxHoldMs: 2000 } }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    w.hooks.enqueue({ url: HOOK, body: "2" });
    await vi.advanceTimersByTimeAsync(1999);
    expect(w.received).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(1);
    expect(w.received.map((r) => r.body)).toEqual(["1", "2"]);
  });

  it("webhook_burst has a default hold ceiling of 30 s", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 5 } }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    await vi.advanceTimersByTimeAsync(29_999);
    expect(w.received).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(1);
    expect(w.received).toHaveLength(1);
  });

  it("webhook_burst: once its times are spent, the next notification releases what it held", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3, maxHoldMs: 60_000 }, times: 1 }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    w.hooks.enqueue({ url: HOOK, body: "2" });
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received.map((r) => r.body)).toEqual(["1", "2"]);
  });

  it("webhook_burst: cleared quirks leave nothing held forever", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3, maxHoldMs: 1000 } }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    w.q.set({});
    await vi.advanceTimersByTimeAsync(1000);
    expect(w.received.map((r) => r.body)).toEqual(["1"]);

    // And a notification queued after the clear releases the held ones at once.
    w.received.length = 0;
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3, maxHoldMs: 60_000 } }] });
    w.hooks.enqueue({ url: HOOK, body: "2" });
    w.q.set({});
    w.hooks.enqueue({ url: HOOK, body: "3" });
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received.map((r) => r.body).sort()).toEqual(["2", "3"]);
  });

  it("webhook_burst: a snapshot loaded with no burst active releases the held deliveries", async () => {
    const w = world();
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3, maxHoldMs: 60_000 } }] });
    w.hooks.enqueue({ url: HOOK, body: "1" });
    const dump = w.fake.store.dump();
    w.q.set({});
    w.fake.reset();
    w.fake.store.load(dump);
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received.map((r) => r.body)).toEqual(["1"]);
  });

  it("webhook_burst counts per subscription: one account's burst never releases another's", async () => {
    const w = world();
    const a = seedAccount(w.fake, "a@example.test");
    const b = seedAccount(w.fake, "b@example.test");
    w.hooks.subscribe({ module: "cal", owner: a, resource: "ra", address: HOOK, meta: { token: "a" } });
    w.hooks.subscribe({ module: "cal", owner: b, resource: "rb", address: HOOK, meta: { token: "b" } });
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 2, maxHoldMs: 60_000 } }] });
    w.hooks.notify("ra", ping);
    w.hooks.notify("rb", ping);
    await vi.advanceTimersByTimeAsync(1000);
    expect(w.received).toHaveLength(0);
    w.hooks.notify("ra", ping);
    await vi.advanceTimersByTimeAsync(0);
    expect(w.received.map((r) => r.body)).toEqual(['{"token":"a"}', '{"token":"a"}']);
    expect(w.hooks.pending()).toMatchObject([{ held: true }]);
  });

  it("webhook_burst releases a subscription's held deliveries when the burst no longer applies to it", async () => {
    const w = world();
    const a = seedAccount(w.fake, "a@example.test");
    w.hooks.subscribe({ module: "cal", owner: a, resource: "ra", address: HOOK, meta: { token: "a" } });
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3, maxHoldMs: 60_000 } }] });
    w.hooks.notify("ra", ping);
    w.q.set({ quirks: [{ name: "webhook_burst", params: { size: 3, maxHoldMs: 60_000 }, scope: { accounts: ["b@example.test"] } }] });
    w.hooks.notify("ra", ping);
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received).toHaveLength(2);
  });

  it("cancels everything on reset", async () => {
    const w = world();
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.notify("r", ping);
    w.fake.reset();
    await vi.advanceTimersByTimeAsync(1000);
    expect(w.received).toHaveLength(0);
    expect(w.hooks.list()).toEqual([]);
    expect(w.hooks.pending()).toEqual([]);
    expect(w.hooks.deliveries()).toEqual([]);
  });

  it("keeps pending deliveries in the store, re-arming them after a load", async () => {
    const w = world();
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.notify("r", ping);
    const dump = w.fake.store.dump();
    expect(dump.slots["webhooks.state"]).toMatchObject({ pending: [expect.objectContaining({ state: "pending" })] });
    w.fake.reset();
    w.fake.store.load(dump);
    expect(w.hooks.pending()).toHaveLength(1);
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received).toHaveLength(1);
  });

  it("cites provider documentation for its delivery quirks, nothing consumer-specific", () => {
    const { q } = world();
    const mine = q.definitions().filter((d) => d.module === "webhooks");
    expect(mine.map((d) => d.name)).toEqual(["webhook_drop", "webhook_duplicate", "webhook_delay", "webhook_reorder", "webhook_burst"]);
    for (const d of mine) {
      expect(d.cites, d.name).toMatch(/Google Calendar API/);
      expect(d.cites, d.name).toMatch(/Microsoft Graph/);
      expect(d.cites, d.name).not.toMatch(/plan|harness|smoke/i);
    }
  });

  it("refuses a bad configuration", () => {
    const { hooks } = world();
    expect(() => hooks.configure({ delayMs: -1 })).toThrow(/delayMs/);
    expect(() => hooks.configure({ maxAttempts: 0 })).toThrow(/maxAttempts/);
  });
});

describe("webhook control plane", () => {
  const call = (fake: Fake, method: string, path: string, body?: unknown) =>
    fake.handle(
      new Request(`http://127.0.0.1${path}`, {
        method,
        ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
      }),
      { allowControl: true },
    );

  it("flushes, reports and configures over /__fake/webhooks*, and fills the webhooks outbox", async () => {
    const w = world();
    w.hooks.subscribe({ module: "cal", resource: "r", address: HOOK });
    w.hooks.notify("r", ping);
    const state = (await (await call(w.fake, "GET", "/__fake/webhooks")).json()) as { subscriptions: unknown[]; pending: unknown[]; config: unknown };
    expect(state.subscriptions).toHaveLength(1);
    expect(state.pending).toHaveLength(1);
    expect(state.config).toEqual({ delayMs: 100, maxAttempts: 3, retryDelayMs: 500 });
    const flushed = await call(w.fake, "POST", "/__fake/webhooks/flush", {});
    expect(await flushed.json()).toMatchObject({ delivered: 1, pending: 0 });
    const outbox = (await (await call(w.fake, "GET", "/__fake/outbox?source=webhooks")).json()) as { outboxes: { webhooks: unknown[] } };
    expect(outbox.outboxes.webhooks).toHaveLength(1);
    const conf = await call(w.fake, "PUT", "/__fake/webhooks/config", { delayMs: 0 });
    expect(await conf.json()).toEqual({ delayMs: 0, maxAttempts: 3, retryDelayMs: 500 });
    expect((await call(w.fake, "PUT", "/__fake/webhooks/config", { delayMs: "x" })).status).toBe(400);
    expect((await call(w.fake, "PUT", "/__fake/webhooks/config", { colour: 1 })).status).toBe(400);
  });
});
