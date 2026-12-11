import { describe, expect, it } from "vitest";
import { accountRef, createFake, defineModule, Store, type ModuleContext } from "../../src/index.ts";

/** A shared service: one counter per fake, with its own slot and control call. */
function createCounter(sctx: ModuleContext): { bump(): number } {
  const slot = sctx.state("n", { init: () => ({ n: 0 }) });
  sctx.control({ method: "GET", path: "/__fake/counter", handler: () => Response.json(slot.get()) });
  return {
    bump: () => ++slot.get().n,
  };
}

/** The accessor pattern: a module-level factory, so every call passes the same one. */
function counter(ctx: ModuleContext): { bump(): number } {
  return ctx.shared("counter", createCounter);
}

function user(name: string, out: { bump(): number }[]) {
  return defineModule({
    name,
    setup(ctx) {
      out.push(counter(ctx));
    },
  });
}

describe("ctx.shared", () => {
  it("gives every module of one fake the same instance, created once under its own name", async () => {
    const got: { bump(): number }[] = [];
    const fake = createFake({ modules: [user("a", got), user("b", got)] });
    expect(got).toHaveLength(2);
    expect(got[0]).toBe(got[1]);
    got[0]!.bump();
    got[1]!.bump();
    expect(fake.store.dump().slots["counter.n"]).toEqual({ n: 2 });
    const res = await fake.handle(new Request("http://127.0.0.1/__fake/counter"), { allowControl: true });
    expect(await res.json()).toEqual({ n: 2 });
  });

  it("gives separate fakes separate instances", () => {
    const one: { bump(): number }[] = [];
    const two: { bump(): number }[] = [];
    createFake({ modules: [user("a", one)] });
    createFake({ modules: [user("a", two)] });
    expect(one[0]).not.toBe(two[0]);
  });

  it("refuses a key that a mounted module already uses as its name, either way round", () => {
    const got: { bump(): number }[] = [];
    const named = defineModule({ name: "counter", setup() {} });
    expect(() => createFake({ modules: [named, user("a", got)] })).toThrow(/counter/);
    expect(() => createFake({ modules: [user("a", got), named] })).toThrow(/counter/);
  });

  it("refuses one key requested with two different factories", () => {
    const clash = defineModule({
      name: "x",
      setup(ctx) {
        ctx.shared("thing", () => 1);
        ctx.shared("thing", () => 2);
      },
    });
    expect(() => createFake({ modules: [clash] })).toThrow(/thing/);
  });

  it("refuses an invalid key", () => {
    const bad = defineModule({
      name: "x",
      setup(ctx) {
        ctx.shared("no spaces", () => 1);
      },
    });
    expect(() => createFake({ modules: [bad] })).toThrow(/invalid/);
  });
});

describe("account refs (the rename rule)", () => {
  it("names an account by provider and subject, which a rename doesn't change", () => {
    const store = new Store({ seed: "s" });
    const a = store.directory.addAccount({ provider: "google", address: "a@example.test", subject: "42" });
    const ref = accountRef(a);
    expect(ref).toBe("google:42");
    store.directory.renameAccount(a.key, "b@example.test");
    expect(accountRef(a)).toBe(ref);
    expect(store.directory.findByRef(ref)?.address).toBe("b@example.test");
  });

  it("finds nothing for an unknown or malformed ref", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test", subject: "42" });
    expect(store.directory.findByRef("google:43")).toBeUndefined();
    expect(store.directory.findByRef("microsoft:42")).toBeUndefined();
    expect(store.directory.findByRef("nocolon")).toBeUndefined();
  });

  it("keeps a subject containing a colon intact (Entra tid:oid)", () => {
    const store = new Store({ seed: "s" });
    const a = store.directory.addAccount({ provider: "microsoft", address: "m@example.test", subject: "t1:o1" });
    expect(accountRef(a)).toBe("microsoft:t1:o1");
    expect(store.directory.findByRef("microsoft:t1:o1")).toBe(a);
  });
});
