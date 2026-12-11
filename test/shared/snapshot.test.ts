import { afterEach, describe, expect, it, vi } from "vitest";
import {
  createFake,
  defineModule,
  quirks,
  SNAPSHOT_FORMAT,
  SNAPSHOT_VERSION,
  SnapshotError,
  webhooks,
  type Fake,
  type Quirks,
  type Snapshot,
  type WebhookDispatcher,
} from "../../src/index.ts";

const HOOK = "http://127.0.0.1:9999/hook";
const T0 = Date.parse("2026-01-06T10:00:00Z");

function world() {
  let real = Date.parse("2030-01-01T00:00:00Z");
  const realNow = () => real;
  const loads: number[] = [];
  let hooks!: WebhookDispatcher;
  let q!: Quirks;
  const received: string[] = [];
  const mod = defineModule({
    name: "thing",
    setup(ctx) {
      const s = ctx.state("data", { init: () => ({ n: 0 }) });
      ctx.state("picky", {
        init: () => ({ ok: true }),
        restore: (json) => {
          if ((json as { ok?: unknown }).ok !== true) throw new Error("picky slot refuses this value");
          return json as { ok: boolean };
        },
      });
      ctx.onLoad(() => loads.push(ctx.clock.now()));
      ctx.control({ method: "POST", path: "/__fake/thing/bump", handler: () => Response.json({ n: ++s.get().n }) });
      hooks = webhooks(ctx);
      q = quirks(ctx);
      q.define({ name: "flaky", description: "d", cites: "c" });
    },
  });
  const fake = createFake({
    seed: "s",
    clock: { realNow, startAt: T0 },
    modules: [mod],
    outbound: async (input, init) => {
      received.push(await new Request(input, init).text());
      return new Response(null, { status: 204 });
    },
  });
  return {
    fake,
    hooks,
    q,
    loads,
    received,
    tick: (ms: number) => {
      real += ms;
    },
  };
}

const ctl = (fake: Fake, method: string, path: string, body?: unknown) =>
  fake.handle(
    new Request(`http://127.0.0.1${path}`, {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );

afterEach(() => {
  vi.useRealTimers();
});

describe("snapshot export", () => {
  it("is a versioned document holding the store, every slot and the clock", async () => {
    const { fake } = world();
    fake.store.directory.addAccount({ provider: "google", address: "a@example.test" });
    await ctl(fake, "POST", "/__fake/thing/bump", {});
    const snap = fake.exportSnapshot();
    expect(snap).toMatchObject({
      format: SNAPSHOT_FORMAT,
      version: SNAPSHOT_VERSION,
      takenAt: "2026-01-06T10:00:00.000Z",
      clock: { nowMs: T0, offsetMs: fake.clock.offsetMs },
    });
    expect(snap.store.slots["thing.data"]).toEqual({ n: 1 });
    expect(snap.store.slots["webhooks.state"]).toEqual({ subscriptions: [], pending: [] });
    expect(snap.store.directory.accounts).toHaveLength(1);
    expect(JSON.parse(JSON.stringify(snap))).toEqual(snap);
  });
});

describe("snapshot import", () => {
  it("restores the whole store and, by default, the virtual instant", async () => {
    const w = world();
    w.fake.store.directory.addAccount({ provider: "google", address: "a@example.test" });
    const snap = w.fake.exportSnapshot();
    const before = w.fake.store.dump();
    w.fake.store.directory.addAccount({ provider: "google", address: "b@example.test" });
    await ctl(w.fake, "POST", "/__fake/thing/bump", {});
    w.fake.store.ids.token("x");
    w.tick(3_600_000);
    w.fake.clock.advance(86_400_000);
    w.fake.importSnapshot(JSON.parse(JSON.stringify(snap)));
    expect(w.fake.store.dump()).toEqual(before);
    expect(w.fake.clock.now()).toBe(T0);
  });

  it("can restore the clock offset instead, or leave the clock alone", () => {
    const w = world();
    const snap = w.fake.exportSnapshot();
    w.tick(1000);
    w.fake.clock.advance(50_000);
    const kept = w.fake.clock.now();
    w.fake.importSnapshot(snap, { clock: "keep" });
    expect(w.fake.clock.now()).toBe(kept);
    w.fake.importSnapshot(snap, { clock: "offset" });
    expect(w.fake.clock.offsetMs).toBe(snap.clock.offsetMs);
    expect(w.fake.clock.now()).toBe(T0 + 1000);
  });

  it("runs onLoad hooks after the import, with the clock already restored", () => {
    const w = world();
    const snap = w.fake.exportSnapshot();
    w.fake.clock.advance(99_000);
    w.fake.importSnapshot(snap);
    expect(w.loads).toEqual([T0]);
  });

  it("carries pending webhook deliveries and re-arms them", async () => {
    vi.useFakeTimers();
    const w = world();
    w.hooks.subscribe({ module: "thing", resource: "r", address: HOOK });
    w.hooks.notify("r", () => ({ url: HOOK, body: "ping" }));
    const snap = w.fake.exportSnapshot();
    w.fake.reset();
    await vi.advanceTimersByTimeAsync(1000);
    expect(w.received).toEqual([]);
    w.fake.importSnapshot(snap);
    await vi.advanceTimersByTimeAsync(100);
    expect(w.received).toEqual(["ping"]);
  });

  it("keeps the run's quirks and the journal, and clears a pending next sign-in", async () => {
    const w = world();
    const a = w.fake.store.directory.addAccount({ provider: "google", address: "a@example.test" });
    const snap = w.fake.exportSnapshot();
    w.q.set({ quirks: [{ name: "flaky" }] });
    await w.fake.handle(new Request("https://nowhere.example.test/x"));
    w.fake.signIn.set(a.key);
    w.fake.importSnapshot(snap);
    expect(w.q.active().map((x) => x.name)).toEqual(["flaky"]);
    expect(w.fake.journal.query()).toHaveLength(1);
    expect(w.fake.signIn.peek()).toBeUndefined();
  });

  it("is atomic: a slot that fails to restore leaves store, clock and hooks as they were, and answers 400", async () => {
    const w = world();
    const good = w.fake.exportSnapshot();
    w.fake.store.directory.addAccount({ provider: "google", address: "a@example.test" });
    await ctl(w.fake, "POST", "/__fake/thing/bump", {});
    w.fake.clock.advance(5000);
    const dump = w.fake.store.dump();
    const now = w.fake.clock.now();
    const poisoned = { ...good, store: { ...good.store, slots: { ...good.store.slots, "thing.picky": { ok: false } } } };
    expect(() => w.fake.importSnapshot(poisoned)).toThrow(SnapshotError);
    expect(() => w.fake.importSnapshot(poisoned)).toThrow(/picky slot refuses/);
    expect(w.fake.store.dump()).toEqual(dump);
    expect(w.fake.clock.now()).toBe(now);
    expect(w.loads).toEqual([]);
    const res = await ctl(w.fake, "PUT", "/__fake/snapshot", poisoned);
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ error: "invalid_snapshot" });
    expect(w.fake.store.dump()).toEqual(dump);
  });

  it("rolls back fully when an onLoad hook throws on the imported state", () => {
    let real = 1_000_000;
    const trap = defineModule({
      name: "trap",
      setup(ctx) {
        const s = ctx.state("data", { init: () => ({ armed: false }) });
        ctx.onLoad(() => {
          if (s.get().armed) throw new Error("hook refuses armed state");
        });
        ctx.control({ method: "POST", path: "/__fake/trap/arm", handler: () => Response.json((s.get().armed = true)) });
      },
    });
    const fake = createFake({ seed: "s", clock: { realNow: () => real, startAt: T0 }, modules: [trap] });
    const armed = fake.exportSnapshot();
    (armed.store.slots["trap.data"] as { armed: boolean }).armed = true;
    real += 10;
    fake.clock.advance(60_000);
    const dump = fake.store.dump();
    const offset = fake.clock.offsetMs;
    expect(() => fake.importSnapshot(armed)).toThrow(/hook refuses armed state/);
    expect(() => fake.importSnapshot(armed)).toThrow(SnapshotError);
    expect(fake.store.dump()).toEqual(dump);
    expect(fake.clock.offsetMs).toBe(offset);
  });

  it("answers 400, not 500, when a hook also refuses the old state during the rollback, and runs every other hook", async () => {
    let refuse = false;
    const heard: number[] = [];
    const sour = defineModule({
      name: "sour",
      setup(ctx) {
        ctx.state("data", { init: () => ({ n: 0 }) });
        ctx.onLoad(() => {
          if (refuse) throw new Error("hook refuses every state");
        });
      },
    });
    const later = defineModule({
      name: "later",
      setup(ctx) {
        const s = ctx.state("data", { init: () => ({ n: 0 }) });
        ctx.onLoad(() => heard.push(s.get().n));
      },
    });
    const fake = createFake({ seed: "s", modules: [sour, later] });
    const snap = fake.exportSnapshot();
    (snap.store.slots["later.data"] as { n: number }).n = 7;
    const dump = fake.store.dump();
    refuse = true;
    const res = await ctl(fake, "PUT", "/__fake/snapshot", snap);
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ error: "invalid_snapshot", message: "hook refuses every state" });
    expect(fake.store.dump()).toEqual(dump);
    // The rollback's load still ran the later module's hook, on the old state.
    expect(heard.at(-1)).toBe(0);
  });

  it("refuses another format version, another format, a malformed document or an unknown slot, changing nothing", () => {
    const w = world();
    const good = w.fake.exportSnapshot();
    w.fake.store.directory.addAccount({ provider: "google", address: "a@example.test" });
    w.fake.clock.advance(5000);
    const dump = w.fake.store.dump();
    const now = w.fake.clock.now();
    const bad: [unknown, RegExp][] = [
      [{ ...good, version: 2 }, /version 2/],
      [{ ...good, version: undefined }, /version/],
      [{ ...good, format: "something-else" }, /format/],
      [null, /object/],
      [{ ...good, clock: { nowMs: "soon" } }, /clock/],
      [{ ...good, store: { ...good.store, slots: { ...good.store.slots, "gone.slot": {} } } }, /gone\.slot/],
      [{ ...good, store: { ids: good.store.ids } }, /store/],
    ];
    for (const [value, message] of bad) {
      expect(() => w.fake.importSnapshot(value), String(message)).toThrow(SnapshotError);
      expect(() => w.fake.importSnapshot(value)).toThrow(message);
      expect(w.fake.store.dump()).toEqual(dump);
      expect(w.fake.clock.now()).toBe(now);
    }
    expect(() => w.fake.importSnapshot(good, { clock: "later" as never })).toThrow(/clock/);
  });
});

describe("snapshot control plane", () => {
  it("exports with GET and imports with PUT (?clock=), refusing bad input with 400s", async () => {
    const w = world();
    const exported = (await (await ctl(w.fake, "GET", "/__fake/snapshot")).json()) as Snapshot;
    expect(exported.version).toBe(SNAPSHOT_VERSION);
    await ctl(w.fake, "POST", "/__fake/thing/bump", {});
    w.fake.clock.advance(1000);
    const res = await ctl(w.fake, "PUT", "/__fake/snapshot", exported);
    expect(res.status).toBe(200);
    expect(await res.json()).toMatchObject({ ok: true, clock: { nowMs: T0 } });
    expect(w.fake.store.dump().slots["thing.data"]).toEqual({ n: 0 });

    const keep = await ctl(w.fake, "PUT", "/__fake/snapshot?clock=keep", exported);
    expect(keep.status).toBe(200);
    const wrong = await ctl(w.fake, "PUT", "/__fake/snapshot", { ...exported, version: 9 });
    expect(wrong.status).toBe(400);
    expect(await wrong.json()).toMatchObject({ error: "unsupported_snapshot_version" });
    const bogus = await ctl(w.fake, "PUT", "/__fake/snapshot?clock=bogus", exported);
    expect(bogus.status).toBe(400);
    expect(await bogus.json()).toMatchObject({ error: "invalid_snapshot" });
    expect((await ctl(w.fake, "PUT", "/__fake/snapshot?colour=red", exported)).status).toBe(400);
  });
});
