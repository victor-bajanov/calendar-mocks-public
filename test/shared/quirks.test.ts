import { describe, expect, it } from "vitest";
import { createFake, defineModule, json, quirks, QuirkConfigError, type Fake, type Json, type Quirks } from "../../src/index.ts";

const API = "https://api.example.test";

/**
 * A module with two routes, an account resolver (the bearer token is the
 * address), an intercepting quirk, a response-altering quirk, a checked
 * behaviour switch and a profile.
 */
function makeFake(): { fake: Fake; q: Quirks } {
  let q!: Quirks;
  const mod = defineModule({
    name: "things",
    setup(ctx) {
      q = quirks(ctx);
      q.define({
        name: "throttle",
        description: "answers 429 with Retry-After",
        cites: "test fixture",
        params: (raw) => {
          const p = (raw ?? {}) as { status?: unknown };
          const status = p.status ?? 429;
          if (typeof status !== "number" || status < 400) throw new Error("status must be a 4xx/5xx number");
          return { status };
        },
        intercept: async ({ params }) => json({ error: "throttled" }, { status: params.status as number, headers: { "retry-after": "1" } }),
      });
      q.define({
        name: "tag_response",
        description: "adds a field to the JSON answer",
        cites: "test fixture",
        intercept: async ({ next }) => {
          const res = await next();
          const body = (await res.json()) as Record<string, unknown>;
          return json({ ...body, tagged: true }, { status: res.status });
        },
      });
      q.define({ name: "stale", description: "handler-checked switch", cites: "test fixture" });
      q.defineProfile("rough", [{ name: "stale" }, { name: "throttle", params: { status: 503 }, scope: { routes: ["things/things.write"] } }]);
      q.resolveAccounts(({ request }) => {
        const auth = request.headers.get("authorization")?.replace(/^Bearer /, "");
        return auth ? ctx.directory.findAccount("test", auth) : undefined;
      });
      ctx.route({
        name: "things.read",
        method: "GET",
        host: "api.example.test",
        path: "/v1/things",
        handler: ({ request }) => {
          const auth = request.headers.get("authorization")?.replace(/^Bearer /, "");
          const account = auth ? ctx.directory.findAccount("test", auth) : undefined;
          return json({ ok: true, stale: q.check("stale", { account: account ?? null, route: "things/things.read" }) !== undefined });
        },
      });
      ctx.route({ name: "things.write", method: "POST", host: "api.example.test", path: "/v1/things", handler: () => json({ ok: true }) });
    },
  });
  const fake = createFake({ seed: "s", modules: [mod] });
  fake.store.directory.addAccount({ provider: "test", address: "a@example.test" });
  fake.store.directory.addAccount({ provider: "test", address: "b@example.test" });
  return { fake, q };
}

const read = (fake: Fake, who = "a@example.test", caller = "app") =>
  fake.handle(new Request(`${API}/v1/things`, { headers: { authorization: `Bearer ${who}` } }), { caller });
const write = (fake: Fake, who = "a@example.test") =>
  fake.handle(new Request(`${API}/v1/things`, { method: "POST", headers: { authorization: `Bearer ${who}` } }), { caller: "app" });

const control = (fake: Fake, method: string, body?: unknown) =>
  fake.handle(
    new Request("http://127.0.0.1/__fake/quirks", {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );

describe("quirk framework", () => {
  it("is well-behaved by default: nothing active, the default profile empty", async () => {
    const { fake, q } = makeFake();
    expect(q.active()).toEqual([]);
    expect((await read(fake)).status).toBe(200);
    const res = await control(fake, "GET");
    const body = (await res.json()) as { profile: string; active: unknown[]; available: { name: string }[]; profiles: { name: string }[] };
    expect(body.profile).toBe("default");
    expect(body.active).toEqual([]);
    expect(body.available.map((a) => a.name)).toEqual(["throttle", "tag_response", "stale"]);
    expect(body.profiles.map((p) => p.name)).toEqual(["default", "rough"]);
  });

  it("intercepts a route, short-circuiting the handler", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "throttle" }] });
    const res = await read(fake);
    expect(res.status).toBe(429);
    expect(res.headers.get("retry-after")).toBe("1");
    expect(fake.journal.query({ route: "things.read" })[0]?.status).toBe(429);
  });

  it("alters a response through next()", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "tag_response" }] });
    expect(await (await read(fake)).json()).toEqual({ ok: true, stale: false, tagged: true });
  });

  it("scopes by route glob, account (address or ref) and caller", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "throttle", scope: { routes: ["things/*.write"] } }] });
    expect((await read(fake)).status).toBe(200);
    expect((await write(fake)).status).toBe(429);

    q.set({ quirks: [{ name: "throttle", scope: { accounts: ["B@example.test"] } }] });
    expect((await read(fake, "a@example.test")).status).toBe(200);
    expect((await read(fake, "b@example.test")).status).toBe(429);

    const b = fake.store.directory.findAccount("test", "b@example.test")!;
    q.set({ quirks: [{ name: "throttle", scope: { accounts: [`test:${b.subject}`] } }] });
    fake.store.directory.renameAccount(b.key, "b2@example.test");
    expect((await read(fake, "b2@example.test")).status).toBe(429);

    q.set({ quirks: [{ name: "throttle", scope: { callers: ["tester"] } }] });
    expect((await read(fake, "a@example.test", "app")).status).toBe(200);
    expect((await read(fake, "a@example.test", "tester")).status).toBe(429);
  });

  it("does not match an account-scoped activation when the request's account is unknown", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "throttle", scope: { accounts: ["a@example.test"] } }] });
    expect((await read(fake, "nobody@example.test")).status).toBe(200);
  });

  it("serves handler-checked switches through check()", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "stale", scope: { accounts: ["b@example.test"] } }] });
    expect(await (await read(fake, "a@example.test")).json()).toMatchObject({ stale: false });
    expect(await (await read(fake, "b@example.test")).json()).toMatchObject({ stale: true });
  });

  it("spends a limited activation, then leaves it listed and inert", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "throttle", times: 2 }] });
    expect((await read(fake)).status).toBe(429);
    expect((await read(fake)).status).toBe(429);
    expect((await read(fake)).status).toBe(200);
    expect(q.active()[0]).toMatchObject({ name: "throttle", times: 2, remaining: 0, fired: 2 });
  });

  it("enables a named profile plus explicit quirks", async () => {
    const { fake, q } = makeFake();
    const active = q.set({ profile: "rough", quirks: [{ name: "tag_response", scope: { routes: ["things/things.read"] } }] });
    expect(active.map((a) => [a.name, a.source])).toEqual([
      ["stale", "profile:rough"],
      ["throttle", "profile:rough"],
      ["tag_response", "explicit"],
    ]);
    expect((await write(fake)).status).toBe(503);
    expect(await (await read(fake)).json()).toEqual({ ok: true, stale: true, tagged: true });
  });

  it("refuses an unknown quirk, profile, bad params or scope, changing nothing", () => {
    const { q } = makeFake();
    q.set({ quirks: [{ name: "stale" }] });
    const before = q.active();
    expect(() => q.set({ quirks: [{ name: "nope" }] })).toThrow(QuirkConfigError);
    expect(() => q.set({ profile: "nope" })).toThrow(/unknown profile/);
    expect(() => q.set({ quirks: [{ name: "throttle", params: { status: 200 } }] })).toThrow(/status/);
    expect(() => q.set({ quirks: [{ name: "stale", params: { x: 1 } }] })).toThrow(/params/);
    expect(() => q.set({ quirks: [{ name: "stale", scope: { planets: ["x"] } as never }] })).toThrow(/scope/);
    expect(() => q.set({ quirks: [{ name: "stale", times: 0 }] })).toThrow(/times/);
    expect(q.active()).toEqual(before);
  });

  it("refuses a duplicate or badly named quirk or profile, and a profile naming an unknown quirk when set", () => {
    const { q } = makeFake();
    expect(() => q.define({ name: "stale", description: "d", cites: "c" })).toThrow(/already/);
    expect(() => q.define({ name: "Bad-Name", description: "d", cites: "c" })).toThrow(/invalid/);
    expect(() => q.defineProfile("rough", [])).toThrow(/already/);
    q.defineProfile("later", [{ name: "defined_later" }]);
    expect(() => q.set({ profile: "later" })).toThrow(/unknown quirk/);
    q.define({ name: "defined_later", description: "d", cites: "c" });
    expect(q.set({ profile: "later" }).map((a) => a.name)).toEqual(["defined_later"]);
  });

  it("is run configuration: kept by reset and by store loads", async () => {
    const { fake, q } = makeFake();
    q.set({ quirks: [{ name: "throttle" }] });
    const dump = fake.store.dump();
    fake.reset();
    fake.store.load(dump);
    expect(q.active().map((a) => a.name)).toEqual(["throttle"]);
  });

  it("is driven over the control plane: PUT replaces, errors are 400s", async () => {
    const { fake, q } = makeFake();
    const ok = await control(fake, "PUT", { profile: "rough" });
    expect(ok.status).toBe(200);
    expect(((await ok.json()) as { profile: string }).profile).toBe("rough");
    expect(q.active()).toHaveLength(2);
    const bad = await control(fake, "PUT", { quirks: [{ name: "nope" }] });
    expect(bad.status).toBe(400);
    expect(await bad.json()).toMatchObject({ error: "invalid_quirks" });
    expect(q.active()).toHaveLength(2);
    const extra = await control(fake, "PUT", { quirks: [], colour: "red" });
    expect(extra.status).toBe(400);
    const cleared = await control(fake, "PUT", {});
    expect(((await cleared.json()) as { active: unknown[] }).active).toEqual([]);
  });
});

describe("quirks across modules (one name, one implementation per module)", () => {
  /** Two provider-like modules that each implement `throttle` their own way; `gcal` alone has `gonly`. */
  function twoModules() {
    const views: Record<string, Quirks> = {};
    const provider = (name: string, host: string, status: number, extra?: (q: Quirks) => void) =>
      defineModule({
        name,
        setup(ctx) {
          const q = quirks(ctx);
          views[name] = q;
          q.define({
            name: "throttle",
            description: `${name} throttling`,
            cites: "test fixture",
            intercept: async () => json({ error: `${name}_throttled` }, { status }),
          });
          q.define({ name: "stuck", description: "switch", cites: "test fixture" });
          extra?.(q);
          ctx.route({ name: "read", method: "GET", host, path: "/v1/x", handler: () => json({ ok: true, stuck: q.check("stuck") !== undefined }) });
        },
      });
    const gcal = provider("gcal", "g.example.test", 429, (q) =>
      q.define({ name: "gonly", description: "google only", cites: "test fixture", intercept: async () => json({ error: "gonly" }, { status: 418 }) }),
    );
    const graph = provider("graph", "m.example.test", 503);
    const fake = createFake({ seed: "s", modules: [gcal, graph] });
    const get = async (host: string) => {
      const res = await fake.handle(new Request(`https://${host}/v1/x`));
      return { status: res.status, body: (await res.json()) as Record<string, unknown> };
    };
    return { fake, views, get };
  }

  it("lets two modules define the same name, refusing only a repeat within one module", () => {
    const { views } = twoModules();
    expect(() => views.gcal!.define({ name: "throttle", description: "d", cites: "c" })).toThrow(/already/);
    expect(views.gcal!.definitions().filter((d) => d.name === "throttle").map((d) => d.module)).toEqual(["gcal", "graph"]);
  });

  it("enables a name for every module that defines it, each running its own implementation on its own routes", async () => {
    const { views, get } = twoModules();
    views.gcal!.set({ quirks: [{ name: "throttle" }] });
    expect(await get("g.example.test")).toEqual({ status: 429, body: { error: "gcal_throttled" } });
    expect(await get("m.example.test")).toEqual({ status: 503, body: { error: "graph_throttled" } });
  });

  it("never runs one module's intercept on another module's routes", async () => {
    const { views, get } = twoModules();
    views.gcal!.set({ quirks: [{ name: "gonly" }] });
    expect((await get("g.example.test")).status).toBe(418);
    expect((await get("m.example.test")).status).toBe(200);
  });

  it("scopes a shared name to some modules", async () => {
    const { views, get } = twoModules();
    views.graph!.set({ quirks: [{ name: "throttle", scope: { modules: ["graph"] } }, { name: "stuck", scope: { modules: ["gcal"] } }] });
    expect(await get("g.example.test")).toEqual({ status: 200, body: { ok: true, stuck: true } });
    expect((await get("m.example.test")).status).toBe(503);
    views.graph!.set({ quirks: [{ name: "stuck", scope: { modules: ["gcal"] } }] });
    expect(await get("m.example.test")).toEqual({ status: 200, body: { ok: true, stuck: false } });
  });

  it("validates params against every module's definition of the name", () => {
    const views: Record<string, Quirks> = {};
    const mod = (name: string, params?: (raw: unknown) => Json) =>
      defineModule({
        name,
        setup(ctx) {
          views[name] = quirks(ctx);
          views[name]!.define({ name: "slow", description: "d", cites: "c", ...(params ? { params } : {}) });
        },
      });
    createFake({ modules: [mod("a", (raw) => ({ ms: Number((raw as { ms?: unknown } | undefined)?.ms ?? 0) })), mod("b")] });
    expect(() => views.a!.set({ quirks: [{ name: "slow", params: { ms: 5 } }] })).toThrow(/b.*no params|no params/);
    expect(views.a!.set({ quirks: [{ name: "slow", params: { ms: 5 }, scope: { modules: ["a"] } }] })).toHaveLength(1);
  });

  it("refuses check() of a name the calling module didn't define", () => {
    const { views } = twoModules();
    expect(() => views.graph!.check("gonly")).toThrow(/gonly/);
  });
});
