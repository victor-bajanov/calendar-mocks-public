import { describe, expect, it } from "vitest";
import { createFake, defineModule, FakeUnimplementedError, json, type Fake } from "../../src/index.ts";

const CTL = "http://127.0.0.1:8788/__fake";
const REAL = Date.UTC(2026, 0, 15, 12);
const PINNED = Date.UTC(2026, 0, 6, 10);

/** A module exercising every extension point the control plane offers. */
const widgets = defineModule({
  name: "widgets",
  setup(ctx) {
    const state = ctx.state("items", { init: () => ({ names: [] as string[] }) });
    ctx.seedSection("widgets", (value) => {
      if (!Array.isArray(value)) throw new Error("widgets must be a list");
      for (const name of value) {
        if (typeof name !== "string") throw new Error("widget names are strings");
        state.get().names.push(name);
      }
      return { added: value.length };
    });
    ctx.outbox("widget-mail", () => state.get().names.map((n) => ({ to: `${n}@example.test` })));
    ctx.control({
      method: "PUT",
      path: "/__fake/widgets",
      handler: async ({ json: body }) => {
        state.get().names = (await body()) as string[];
        return new Response(null, { status: 204 });
      },
    });
    ctx.route({
      name: "ping",
      method: "GET",
      host: "api.example.test",
      path: "/ping",
      handler: () => json({ pong: true }),
    });
  },
});

function makeFake(): Fake {
  return createFake({ seed: "s", clock: { realNow: () => REAL, startAt: PINNED }, modules: [widgets] });
}

/** A control client as the standalone server's loopback port would hand it over. */
async function call(
  fake: Fake,
  method: string,
  path: string,
  body?: unknown,
  ctx: Parameters<Fake["handle"]>[1] = {},
  headers: Record<string, string> = method === "GET" ? {} : { "content-type": "application/json" },
) {
  const init: RequestInit = { method, headers };
  if (body !== undefined) init.body = typeof body === "string" ? body : JSON.stringify(body);
  const res = await fake.handle(new Request(`${CTL}${path}`, init), { allowControl: true, ...ctx });
  const text = await res.text();
  return { status: res.status, body: text ? (JSON.parse(text) as Record<string, unknown>) : null };
}

describe("control plane access", () => {
  it.each(["http://127.0.0.1:8788", "http://localhost:8788", "http://[::1]:8788", "http://127.9.8.7"])(
    "is served on loopback host %s when control is granted",
    async (origin) => {
      const fake = makeFake();
      expect((await fake.handle(new Request(`${origin}/__fake/clock`), { allowControl: true })).status).toBe(200);
    },
  );

  it("is refused by default: a caller must opt in with allowControl: true", async () => {
    const fake = makeFake();
    const res = await fake.handle(new Request(`${CTL}/clock`));
    expect(res.status).toBe(403);
    expect(await res.json()).toMatchObject({ error: "fake_control_forbidden" });
    expect((await fake.fetch(`${CTL}/clock`)).status).toBe(403);
    expect((await call(fake, "POST", "/reset", undefined, { caller: "app", allowControl: false })).status).toBe(403);
  });

  it("is refused on any other host, even when granted", async () => {
    const fake = makeFake();
    const res = await fake.handle(
      new Request("https://api.example.test/__fake/reset", { method: "POST", headers: { "content-type": "application/json" } }),
      { allowControl: true },
    );
    expect(res.status).toBe(403);
    expect(await res.json()).toMatchObject({ error: "fake_control_loopback_only" });
  });

  it("is refused to a non-loopback peer, and allowed to a loopback one", async () => {
    const fake = makeFake();
    expect((await call(fake, "GET", "/clock", undefined, { remoteAddress: "192.0.2.10" })).status).toBe(403);
    expect((await call(fake, "GET", "/clock", undefined, { remoteAddress: "::ffff:127.0.0.1" })).status).toBe(200);
    expect((await call(fake, "GET", "/clock", undefined, { remoteAddress: "::1" })).status).toBe(200);
  });

  it("treats a missing peer as not loopback unless control was granted", async () => {
    const fake = makeFake();
    expect((await fake.handle(new Request(`${CTL}/clock`), { remoteAddress: "127.0.0.1" })).status).toBe(403);
    expect((await fake.handle(new Request(`${CTL}/clock`), { allowControl: true })).status).toBe(200);
  });

  it.each([
    ["no content-type", {}],
    ["text/plain (a browser's simple POST)", { "content-type": "text/plain" }],
    ["a form", { "content-type": "application/x-www-form-urlencoded" }],
  ])("refuses a mutating call with %s (415), changing nothing", async (_label, headers) => {
    const fake = makeFake();
    await call(fake, "POST", "/clock", { advanceMs: 1 });
    const res = await call(fake, "POST", "/clock", { advanceMs: 1000 }, {}, headers);
    expect(res).toMatchObject({ status: 415, body: { error: "unsupported_media_type" } });
    const reset = await call(fake, "POST", "/reset", undefined, {}, headers);
    expect(reset.status).toBe(415);
    expect(fake.clock.now()).toBe(PINNED + 1);
  });

  it("accepts application/json with parameters, and reads need no content-type", async () => {
    const fake = makeFake();
    const res = await call(fake, "POST", "/clock", { advanceMs: 5 }, {}, { "content-type": "Application/JSON; charset=utf-8" });
    expect(res.status).toBe(200);
    expect((await call(fake, "GET", "/journal", undefined, {}, {})).status).toBe(200);
  });

  it("answers an unknown control call with 501", async () => {
    const fake = makeFake();
    expect(await call(fake, "PUT", "/quirks", {})).toMatchObject({
      status: 501,
      body: { error: "fake_unimplemented", kind: "control", what: "control PUT /__fake/quirks" },
    });
    expect((await call(fake, "DELETE", "/clock")).status).toBe(501);
  });

  it("is never journaled", async () => {
    const fake = makeFake();
    await call(fake, "GET", "/clock");
    await call(fake, "GET", "/journal");
    expect(fake.journal.lastSeq).toBe(0);
  });

  it("refuses malformed JSON with 400", async () => {
    const fake = makeFake();
    expect(await call(fake, "POST", "/seed", "{nope")).toMatchObject({ status: 400, body: { error: "invalid_json" } });
  });
});

describe("POST /__fake/seed", () => {
  it("adds tenants and accounts and runs module sections", async () => {
    const fake = makeFake();
    const res = await call(fake, "POST", "/seed", {
      tenants: [{ id: "t1", provider: "microsoft", kind: "entra", domain: "contoso.test" }],
      accounts: [
        { provider: "microsoft", address: "a@contoso.test", tenant: "t1", subject: "oid-a", attributes: { teams: false } },
        { provider: "google", address: "b@example.test", displayName: "Bee" },
      ],
      widgets: ["w1", "w2"],
    });
    expect(res.status).toBe(200);
    expect(res.body).toMatchObject({
      tenants: [{ id: "t1" }],
      accounts: [{ key: "microsoft:a@contoso.test", subject: "oid-a" }, { key: "google:b@example.test", displayName: "Bee" }],
      sections: { widgets: { added: 2 } },
    });
    expect(fake.store.directory.findAccount("microsoft", "a@contoso.test")?.attributes).toEqual({ teams: false });
  });

  it("applies nothing when a section is unknown", async () => {
    const fake = makeFake();
    const res = await call(fake, "POST", "/seed", {
      accounts: [{ provider: "google", address: "a@example.test" }],
      gadgets: [],
    });
    expect(res).toMatchObject({ status: 501, body: { kind: "seed_section", what: 'seed section "gadgets"' } });
    expect(fake.store.directory.accounts()).toEqual([]);
  });

  it("applies nothing when an account or a module section is invalid", async () => {
    const fake = makeFake();
    const bad = await call(fake, "POST", "/seed", {
      accounts: [{ provider: "google", address: "a@example.test" }, { provider: "google", address: "a@example.test" }],
    });
    expect(bad).toMatchObject({ status: 400, body: { error: "invalid_seed" } });
    expect(bad.body?.message).toMatch(/already exists/);
    expect(fake.store.directory.accounts()).toEqual([]);

    const badSection = await call(fake, "POST", "/seed", {
      accounts: [{ provider: "google", address: "a@example.test" }],
      widgets: ["ok", 7],
    });
    expect(badSection).toMatchObject({ status: 400, body: { error: "invalid_seed", message: "widget names are strings" } });
    expect(fake.store.directory.accounts()).toEqual([]);
    expect(fake.store.dump().slots["widgets.items"]).toEqual({ names: [] });
  });

  it("answers 501, applying nothing, when a section meets something it doesn't model", async () => {
    const fake = createFake({
      modules: [
        widgets,
        defineModule({
          name: "strict",
          setup: (ctx) =>
            ctx.seedSection("strict", () => {
              throw new FakeUnimplementedError({ what: "seed field recurrence" });
            }),
        }),
      ],
    });
    const res = await call(fake, "POST", "/seed", { widgets: ["w"], strict: {} });
    expect(res).toMatchObject({ status: 501, body: { error: "fake_unimplemented", what: "seed field recurrence" } });
    expect(fake.store.dump().slots["widgets.items"]).toEqual({ names: [] });
  });

  /**
   * The seed contract: a section handler mutates only its state slots (which
   * the rollback restores) and defers anything else to `afterCommit`; a
   * module keeping derived state outside its slots rebuilds it in `onLoad`.
   */
  function sideEffects() {
    const external: string[] = [];
    let derived: string[] = [];
    const module = defineModule({
      name: "cache",
      setup(ctx) {
        const slot = ctx.state("names", { init: () => ({ names: [] as string[] }) });
        ctx.onLoad(() => {
          derived = slot.get().names.map((n) => n.toUpperCase());
        });
        ctx.seedSection("cache", (value, { afterCommit }) => {
          for (const n of value as string[]) slot.get().names.push(n);
          derived = slot.get().names.map((n) => n.toUpperCase());
          afterCommit(() => {
            external.push(...(value as string[]));
          });
          return null;
        });
      },
    });
    const fake = createFake({ seed: "s", modules: [module, widgets] });
    return { fake, external, derived: () => derived };
  }

  it("runs afterCommit steps only once the whole seed has succeeded", async () => {
    const { fake, external } = sideEffects();
    expect((await call(fake, "POST", "/seed", { cache: ["a"], widgets: ["w"] })).status).toBe(200);
    expect(external).toEqual(["a"]);
  });

  it("skips afterCommit steps and runs onLoad hooks when a later section fails", async () => {
    const { fake, external, derived } = sideEffects();
    await call(fake, "POST", "/seed", { cache: ["a"] });
    const res = await call(fake, "POST", "/seed", { cache: ["b"], widgets: [7] });
    expect(res.status).toBe(400);
    expect(external).toEqual(["a"]);
    expect(fake.store.dump().slots["cache.names"]).toEqual({ names: ["a"] });
    expect(derived()).toEqual(["A"]);
  });

  it("answers the section's 400 when an onLoad hook also refuses the old state during the rollback", async () => {
    let refuse = false;
    const sour = defineModule({
      name: "sour",
      setup(ctx) {
        ctx.state("v", { init: () => ({ v: 0 }) });
        ctx.onLoad(() => {
          if (refuse) throw new Error("hook refuses every state");
        });
      },
    });
    const fake = createFake({ seed: "s", modules: [sour, widgets] });
    refuse = true;
    const res = await call(fake, "POST", "/seed", { widgets: [7] });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_seed", message: "widget names are strings" } });
    expect(fake.store.dump().slots["widgets.items"]).toEqual({ names: [] });
  });

  it("keeps a committed seed when an afterCommit step fails, answering 500", async () => {
    const fake = createFake({
      modules: [
        defineModule({
          name: "late",
          setup(ctx) {
            const slot = ctx.state("v", { init: () => ({ v: 0 }) });
            ctx.seedSection("late", (_value, { afterCommit }) => {
              slot.get().v = 1;
              afterCommit(() => {
                throw new Error("delivery failed");
              });
            });
          },
        }),
      ],
    });
    const res = await call(fake, "POST", "/seed", { late: true });
    expect(res).toMatchObject({ status: 500, body: { error: "fake_internal_error", message: "delivery failed" } });
    expect(fake.store.dump().slots["late.v"]).toEqual({ v: 1 });
  });

  it("refuses a seed that isn't an object, or malformed core sections", async () => {
    const fake = makeFake();
    expect((await call(fake, "POST", "/seed", [])).status).toBe(400);
    expect((await call(fake, "POST", "/seed", { accounts: {} })).status).toBe(400);
    expect((await call(fake, "POST", "/seed", { accounts: [{ address: "a@example.test" }] })).status).toBe(400);
    expect((await call(fake, "POST", "/seed", { tenants: [{ provider: "google" }] })).status).toBe(400);
  });
});

describe("POST /__fake/reset", () => {
  it("empties the store, the journal and the next sign-in, keeping the clock", async () => {
    const fake = makeFake();
    await call(fake, "POST", "/seed", { accounts: [{ provider: "google", address: "a@example.test" }], widgets: ["w"] });
    await call(fake, "PUT", "/next-sign-in", { address: "a@example.test" });
    await call(fake, "POST", "/clock", { advanceMs: 1000 });
    await fake.handle(new Request("https://api.example.test/ping"));
    const res = await call(fake, "POST", "/reset");
    expect(res).toMatchObject({ status: 200, body: { ok: true, seed: "s" } });
    expect(fake.store.directory.accounts()).toEqual([]);
    expect(fake.store.dump().slots["widgets.items"]).toEqual({ names: [] });
    expect(fake.journal.query()).toEqual([]);
    expect(fake.signIn.peek()).toBeUndefined();
    expect(fake.clock.now()).toBe(PINNED + 1000);
  });

  it("restarts the id sequence, optionally under a new seed", async () => {
    const fake = makeFake();
    const first = fake.store.ids.token("x");
    await call(fake, "POST", "/reset");
    expect(fake.store.ids.token("x")).toBe(first);
    expect(await call(fake, "POST", "/reset", { seed: "other" })).toMatchObject({ body: { seed: "other" } });
    expect(fake.store.ids.seed).toBe("other");
  });

  it("refuses a non-string seed", async () => {
    const fake = makeFake();
    expect((await call(fake, "POST", "/reset", { seed: 4 })).status).toBe(400);
  });
});

describe("/__fake/clock", () => {
  it("reads the virtual clock", async () => {
    const fake = makeFake();
    expect(await call(fake, "GET", "/clock")).toEqual({
      status: 200,
      body: { now: "2026-01-06T10:00:00.000Z", nowMs: PINNED, offsetMs: PINNED - REAL },
    });
  });

  it("jumps to an instant or forward by an amount", async () => {
    const fake = makeFake();
    expect(await call(fake, "POST", "/clock", { instant: "2026-02-01T00:00:00Z" })).toMatchObject({
      body: { now: "2026-02-01T00:00:00.000Z" },
    });
    expect(await call(fake, "POST", "/clock", { advanceMs: 60_000 })).toMatchObject({
      body: { now: "2026-02-01T00:01:00.000Z" },
    });
  });

  it.each([{}, { instant: "2026-01-01T00:00:00Z", advanceMs: 1 }, { instant: "nope" }, { advanceMs: -5 }, { advanceMs: "5" }, { offsetMs: 5 }])(
    "refuses %j with 400",
    async (body) => {
      const fake = makeFake();
      expect((await call(fake, "POST", "/clock", body)).status).toBe(400);
      expect(fake.clock.now()).toBe(PINNED);
    },
  );
});

describe("/__fake/next-sign-in", () => {
  async function seeded() {
    const fake = makeFake();
    await call(fake, "POST", "/seed", {
      accounts: [
        { provider: "google", address: "a@example.test" },
        { provider: "google", address: "both@example.test" },
        { provider: "microsoft", address: "both@example.test" },
      ],
    });
    return fake;
  }

  it("names the account the next authorize request signs in as, once", async () => {
    const fake = await seeded();
    expect(await call(fake, "PUT", "/next-sign-in", { address: "A@example.test" })).toMatchObject({
      status: 200,
      body: { nextSignIn: { key: "google:a@example.test" } },
    });
    expect(await call(fake, "GET", "/next-sign-in")).toMatchObject({ body: { nextSignIn: { key: "google:a@example.test" } } });
    expect(fake.signIn.take("microsoft")).toBeUndefined();
    expect(fake.signIn.take("google")?.key).toBe("google:a@example.test");
    expect(fake.signIn.take("google")).toBeUndefined();
  });

  it("needs a provider when the address has accounts on several", async () => {
    const fake = await seeded();
    expect(await call(fake, "PUT", "/next-sign-in", { address: "both@example.test" })).toMatchObject({
      status: 400,
      body: { error: "ambiguous_account" },
    });
    expect(await call(fake, "PUT", "/next-sign-in", { address: "both@example.test", provider: "microsoft" })).toMatchObject({
      body: { nextSignIn: { key: "microsoft:both@example.test" } },
    });
  });

  it("follows the account through a rename", async () => {
    const fake = await seeded();
    await call(fake, "PUT", "/next-sign-in", { address: "a@example.test" });
    fake.store.directory.renameAccount("google:a@example.test", "renamed@example.test");
    expect(fake.signIn.take("google")?.key).toBe("google:renamed@example.test");
  });

  it("refuses an unknown account and clears on null", async () => {
    const fake = await seeded();
    expect(await call(fake, "PUT", "/next-sign-in", { address: "ghost@example.test" })).toMatchObject({
      status: 400,
      body: { error: "unknown_account" },
    });
    await call(fake, "PUT", "/next-sign-in", { address: "a@example.test" });
    expect(await call(fake, "PUT", "/next-sign-in", { address: null })).toMatchObject({ body: { nextSignIn: null } });
    expect(fake.signIn.peek()).toBeUndefined();
    expect((await call(fake, "PUT", "/next-sign-in", { address: 3 })).status).toBe(400);
  });
});

describe("POST /__fake/accounts/delete", () => {
  /** Keeps per-account state the three ways modules do: keyed by subject, by ref, and as records naming the ref. */
  const holder = defineModule({
    name: "holder",
    setup(ctx) {
      const data = ctx.state("data", {
        init: () => ({
          bySubject: {} as Record<string, unknown>,
          byRef: {} as Record<string, unknown>,
          records: [] as { owner: string; n: number }[],
        }),
      });
      ctx.seedSection("holder", (value) => {
        for (const address of value as string[]) {
          const a = ctx.directory.findAccounts(address)[0]!;
          const ref = `${a.provider}:${a.subject}`;
          data.get().bySubject[a.subject] = { address };
          data.get().byRef[ref] = { address };
          data.get().records.push({ owner: ref, n: data.get().records.length });
        }
        return null;
      });
    },
  });

  async function world() {
    const fake = createFake({ seed: "s", modules: [holder] });
    const seeded = await call(fake, "POST", "/seed", {
      accounts: [
        { provider: "google", address: "b@example.test", subject: "100" },
        { provider: "microsoft", address: "b@example.test", subject: "m-100" },
        { provider: "google", address: "c@example.test", subject: "200" },
      ],
      holder: ["c@example.test", "b@example.test"],
    });
    expect(seeded.status).toBe(200);
    return fake;
  }

  it("removes the account and every slot entry keyed by its subject or ref, or naming it", async () => {
    const fake = await world();
    const res = await call(fake, "POST", "/accounts/delete", { address: "B@example.test", provider: "google" });
    expect(res).toMatchObject({ status: 200, body: { deleted: { provider: "google", address: "b@example.test", subject: "100" } } });
    const dump = fake.store.dump();
    expect(dump.directory.accounts.map((a) => a.key)).toEqual(["microsoft:b@example.test", "google:c@example.test"]);
    expect(dump.slots["holder.data"]).toEqual({
      bySubject: { "200": { address: "c@example.test" } },
      byRef: { "google:200": { address: "c@example.test" } },
      records: [{ owner: "google:200", n: 0 }],
    });
    // The other provider's account at the same address is untouched.
    expect(fake.store.directory.findAccount("microsoft", "b@example.test")?.subject).toBe("m-100");
  });

  it("refuses an unknown, ambiguous or malformed request, changing nothing", async () => {
    const fake = await world();
    const dump = fake.store.dump();
    expect(await call(fake, "POST", "/accounts/delete", { address: "b@example.test" })).toMatchObject({ status: 400, body: { error: "ambiguous_account" } });
    expect(await call(fake, "POST", "/accounts/delete", { address: "z@example.test" })).toMatchObject({ status: 400, body: { error: "unknown_account" } });
    expect(await call(fake, "POST", "/accounts/delete", { address: 7 })).toMatchObject({ status: 400, body: { error: "invalid_account_delete" } });
    expect(await call(fake, "POST", "/accounts/delete", { address: "c@example.test", colour: "red" })).toMatchObject({ status: 400, body: { error: "invalid_account_delete" } });
    expect(fake.store.dump()).toEqual(dump);
  });

  it("rolls everything back, hooks' changes included, when a slot refuses the purged dump", async () => {
    const picky = defineModule({
      name: "picky",
      setup(ctx) {
        const s = ctx.state("data", {
          init: () => ({ owners: [] as string[], touched: false }),
          // Refuses any dump taken after its hook ran: the purge can't be loaded.
          restore: (json) => {
            const v = json as { owners: string[]; touched: boolean };
            if (v.touched) throw new Error("picky refuses the purged state");
            return v;
          },
        });
        ctx.seedSection("picky", (value) => {
          s.get().owners.push(...(value as string[]));
          return null;
        });
        ctx.onAccountDelete(() => {
          s.get().touched = true;
        });
      },
    });
    const fake = createFake({ seed: "s", modules: [holder, picky] });
    expect(
      (
        await call(fake, "POST", "/seed", {
          accounts: [
            { provider: "google", address: "b@example.test", subject: "100" },
            { provider: "google", address: "c@example.test", subject: "200" },
          ],
          holder: ["b@example.test"],
          picky: ["google:100", "google:200"],
        })
      ).status,
    ).toBe(200);
    const dump = fake.store.dump();
    const res = await call(fake, "POST", "/accounts/delete", { address: "b@example.test" });
    expect(res.status).not.toBe(200);
    expect(fake.store.dump()).toEqual(dump);
  });

  it("is loopback-only, like every control call", async () => {
    const fake = await world();
    const res = await fake.handle(new Request(`${CTL}/accounts/delete`, { method: "POST", body: JSON.stringify({ address: "c@example.test" }) }), { allowControl: false });
    expect(res.status).not.toBe(200);
    expect(fake.store.directory.findAccount("google", "c@example.test")).toBeDefined();
  });
});

describe("GET /__fake/journal", () => {
  it("returns filtered entries and the cursor to read on from", async () => {
    const fake = makeFake();
    await fake.handle(new Request("https://api.example.test/ping"), { caller: "app" });
    await fake.handle(new Request("https://api.example.test/ping"), { caller: "tester" });
    await fake.handle(new Request("https://api.example.test/nope"), { caller: "app" });
    const all = await call(fake, "GET", "/journal");
    expect(all.body).toMatchObject({ lastSeq: 3 });
    expect((all.body!.entries as unknown[]).length).toBe(3);
    const filtered = await call(fake, "GET", "/journal?caller=app&route=ping&since=0&limit=5&direction=inbound");
    expect((filtered.body!.entries as { seq: number }[]).map((e) => e.seq)).toEqual([1]);
    const faults = await call(fake, "GET", "/journal?fault=true");
    expect((faults.body!.entries as { seq: number }[]).map((e) => e.seq)).toEqual([3]);
    const unimpl = await call(fake, "GET", "/journal?unimplemented=true");
    expect((unimpl.body!.entries as { seq: number }[]).map((e) => e.seq)).toEqual([3]);
    const prefix = await call(fake, "GET", "/journal?pathPrefix=/pi&method=get&host=api.example.test&status=200&module=widgets");
    expect((prefix.body!.entries as { seq: number }[]).map((e) => e.seq)).toEqual([1, 2]);
  });

  it("refuses an unknown or malformed filter with 400", async () => {
    const fake = makeFake();
    expect(await call(fake, "GET", "/journal?verb=GET")).toMatchObject({ status: 400, body: { error: "invalid_query" } });
    expect((await call(fake, "GET", "/journal?since=abc")).status).toBe(400);
    expect((await call(fake, "GET", "/journal?unimplemented=yes")).status).toBe(400);
    expect((await call(fake, "GET", "/journal?direction=sideways")).status).toBe(400);
    expect((await call(fake, "GET", "/journal?fault=1")).status).toBe(400);
  });
});

describe("GET /__fake/state, /__fake/outbox, /__fake/routes", () => {
  it("serialises the whole store with the clock", async () => {
    const fake = makeFake();
    await call(fake, "POST", "/seed", { accounts: [{ provider: "google", address: "a@example.test" }], widgets: ["w"] });
    const res = await call(fake, "GET", "/state");
    expect(res.body).toMatchObject({
      clock: { nowMs: PINNED },
      store: {
        directory: { accounts: [{ key: "google:a@example.test" }] },
        slots: { "widgets.items": { names: ["w"] } },
      },
    });
  });

  it("collects every registered outbox, or one by name", async () => {
    const fake = makeFake();
    await call(fake, "POST", "/seed", { widgets: ["w"] });
    expect(await call(fake, "GET", "/outbox")).toEqual({
      status: 200,
      body: { outboxes: { "widget-mail": [{ to: "w@example.test" }] } },
    });
    expect(await call(fake, "GET", "/outbox?source=widget-mail")).toMatchObject({
      body: { outboxes: { "widget-mail": [{ to: "w@example.test" }] } },
    });
    expect(await call(fake, "GET", "/outbox?source=sms")).toMatchObject({ status: 400, body: { error: "unknown_outbox" } });
  });

  it("lists the data-plane and control routes", async () => {
    const fake = makeFake();
    const res = await call(fake, "GET", "/routes");
    expect(res.body!.routes).toEqual([
      { module: "widgets", name: "ping", method: "GET", hosts: ["api.example.test"], path: "/ping", query: [], headers: [] },
    ]);
    expect(res.body!.control).toContainEqual({ module: "widgets", method: "PUT", path: "/__fake/widgets" });
    expect(res.body!.control).toContainEqual({ module: "core", method: "POST", path: "/__fake/reset" });
  });
});

describe("module control routes", () => {
  it("serves a module's control call under the same loopback rule", async () => {
    const fake = makeFake();
    expect((await call(fake, "PUT", "/widgets", ["x", "y"])).status).toBe(204);
    expect(fake.store.dump().slots["widgets.items"]).toEqual({ names: ["x", "y"] });
    const res = await fake.handle(
      new Request("https://api.example.test/__fake/widgets", {
        method: "PUT",
        body: "[]",
        headers: { "content-type": "application/json" },
      }),
      { allowControl: true },
    );
    expect(res.status).toBe(403);
  });

  it("refuses a control path outside /__fake/ or one already taken", () => {
    const mount = (path: string) =>
      createFake({
        modules: [defineModule({ name: "m", setup: (ctx) => ctx.control({ method: "GET", path, handler: () => new Response() }) })],
      });
    expect(() => mount("/elsewhere")).toThrow(/\/__fake\//);
    expect(() => mount("/__fake/clock")).toThrow(/already registered by core/);
  });

  it("refuses a seed section or outbox registered twice, or a reserved section", () => {
    const mount = (setup: Parameters<typeof defineModule>[0]["setup"]) => createFake({ modules: [defineModule({ name: "m", setup })] });
    expect(() => mount((ctx) => ctx.seedSection("accounts", () => null))).toThrow(/reserved|already/);
    expect(() =>
      mount((ctx) => {
        ctx.outbox("o", () => []);
        ctx.outbox("o", () => []);
      }),
    ).toThrow(/outbox o/);
  });
});
