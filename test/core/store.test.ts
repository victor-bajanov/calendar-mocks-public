import { describe, expect, it } from "vitest";
import { Store } from "../../src/core/store.ts";

describe("Store directory", () => {
  it("adds tenants with a deterministic id when none is given", () => {
    const a = new Store({ seed: "s" });
    const b = new Store({ seed: "s" });
    const ta = a.directory.addTenant({ provider: "microsoft", kind: "entra", domain: "contoso.test" });
    const tb = b.directory.addTenant({ provider: "microsoft", kind: "entra", domain: "contoso.test" });
    expect(ta.id).toBe(tb.id);
    expect(ta).toMatchObject({ provider: "microsoft", kind: "entra", domain: "contoso.test", attributes: {} });
  });

  it("keeps a given tenant id and refuses a duplicate", () => {
    const store = new Store({ seed: "s" });
    store.directory.addTenant({ id: "t-1", provider: "google", kind: "workspace" });
    expect(() => store.directory.addTenant({ id: "t-1", provider: "google", kind: "workspace" })).toThrow(
      /tenant t-1 already exists/,
    );
  });

  it("adds an account keyed by provider and lowercased address", () => {
    const store = new Store({ seed: "s" });
    const acct = store.directory.addAccount({
      provider: "google",
      address: "Alice@Example.test",
      displayName: "Alice",
      subject: "100000000000000000001",
    });
    expect(acct).toEqual({
      key: "google:alice@example.test",
      provider: "google",
      address: "alice@example.test",
      subject: "100000000000000000001",
      displayName: "Alice",
      tenant: null,
      aliases: [],
      attributes: {},
    });
  });

  it("lets the same address exist once per provider", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test" });
    store.directory.addAccount({ provider: "microsoft", address: "a@example.test" });
    expect(() => store.directory.addAccount({ provider: "google", address: "A@example.test" })).toThrow(
      /already exists/,
    );
    expect(store.directory.findAccounts("a@example.test").map((a) => a.provider)).toEqual([
      "google",
      "microsoft",
    ]);
  });

  it("defaults the display name to the address's local part", () => {
    const store = new Store({ seed: "s" });
    expect(store.directory.addAccount({ provider: "google", address: "bob@example.test" }).displayName).toBe(
      "bob",
    );
  });

  it("mints a subject with the provider's registered generator, else a uuid", () => {
    const store = new Store({ seed: "s" });
    store.directory.setSubjectGenerator("google", (ids) => ids.token("google-subject", { length: 21, alphabet: "0123456789" }));
    const g = store.directory.addAccount({ provider: "google", address: "g@example.test" });
    const m = store.directory.addAccount({ provider: "microsoft", address: "m@example.test" });
    expect(g.subject).toMatch(/^\d{21}$/);
    expect(m.subject).toMatch(/^[0-9a-f]{8}-[0-9a-f]{4}-4/);
  });

  it("refuses a second subject generator for one provider", () => {
    const store = new Store({ seed: "s" });
    store.directory.setSubjectGenerator("google", () => "x");
    expect(() => store.directory.setSubjectGenerator("google", () => "y")).toThrow(/already/);
  });

  it("refuses a duplicate subject within a provider", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test", subject: "1" });
    expect(() => store.directory.addAccount({ provider: "google", address: "b@example.test", subject: "1" })).toThrow(
      /subject/,
    );
  });

  it("refuses an account naming an unknown tenant, or one of another provider", () => {
    const store = new Store({ seed: "s" });
    store.directory.addTenant({ id: "t-g", provider: "google", kind: "workspace" });
    expect(() => store.directory.addAccount({ provider: "google", address: "a@example.test", tenant: "nope" })).toThrow(
      /unknown tenant/,
    );
    expect(() =>
      store.directory.addAccount({ provider: "microsoft", address: "a@example.test", tenant: "t-g" }),
    ).toThrow(/provider/);
  });

  it("refuses an address that isn't one", () => {
    const store = new Store({ seed: "s" });
    expect(() => store.directory.addAccount({ provider: "google", address: "nope" })).toThrow(/address/);
  });

  it("finds accounts by address, alias, subject and key", () => {
    const store = new Store({ seed: "s" });
    const acct = store.directory.addAccount({
      provider: "google",
      address: "a@example.test",
      aliases: ["Alias@Example.test"],
      subject: "42",
    });
    expect(store.directory.findAccount("google", "alias@example.test")).toBe(acct);
    expect(store.directory.findAccount("google", "A@EXAMPLE.TEST")).toBe(acct);
    expect(store.directory.findAccount("microsoft", "a@example.test")).toBeUndefined();
    expect(store.directory.findBySubject("google", "42")).toBe(acct);
    expect(store.directory.getAccount("google:a@example.test")).toBe(acct);
    expect(store.directory.accounts()).toEqual([acct]);
  });

  it("refuses an alias that collides with another account's address", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test" });
    expect(() =>
      store.directory.addAccount({ provider: "google", address: "b@example.test", aliases: ["a@example.test"] }),
    ).toThrow(/already/);
  });
});

describe("Store directory keys", () => {
  it("refuses to overwrite an existing key, even after an address was edited in place", () => {
    const store = new Store({ seed: "s" });
    const acct = store.directory.addAccount({ provider: "google", address: "a@example.test", subject: "1" });
    acct.address = "moved@example.test"; // a careless module edit; the key is still google:a@example.test
    expect(() => store.directory.addAccount({ provider: "google", address: "a@example.test", subject: "2" })).toThrow(
      /google:a@example\.test already exists/,
    );
    expect(store.directory.getAccount("google:a@example.test")?.subject).toBe("1");
    expect(store.directory.accounts()).toHaveLength(1);
  });

  it("renames an account by re-keying it, keeping its subject, tenant and position", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "first@example.test" });
    store.directory.addAccount({ provider: "google", address: "a@example.test", subject: "42", aliases: ["al@example.test"] });
    store.directory.addAccount({ provider: "google", address: "last@example.test" });
    const renamed = store.directory.renameAccount("google:a@example.test", "B@example.test");
    expect(renamed).toMatchObject({ key: "google:b@example.test", address: "b@example.test", subject: "42" });
    expect(store.directory.getAccount("google:a@example.test")).toBeUndefined();
    expect(store.directory.getAccount("google:b@example.test")).toBe(renamed);
    expect(store.directory.findBySubject("google", "42")).toBe(renamed);
    expect(store.directory.findAccount("google", "a@example.test")).toBeUndefined();
    expect(store.directory.findAccount("google", "al@example.test")).toBe(renamed);
    expect(store.directory.accounts().map((a) => a.address)).toEqual([
      "first@example.test",
      "b@example.test",
      "last@example.test",
    ]);
  });

  it("renames onto one of the account's own aliases, dropping that alias", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test", aliases: ["b@example.test"] });
    expect(store.directory.renameAccount("google:a@example.test", "b@example.test").aliases).toEqual([]);
  });

  it("refuses a rename onto another account's address or alias, or of an unknown key, changing nothing", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test" });
    store.directory.addAccount({ provider: "google", address: "b@example.test", aliases: ["c@example.test"] });
    const before = store.directory.toJSON();
    expect(() => store.directory.renameAccount("google:a@example.test", "b@example.test")).toThrow(/already exists/);
    expect(() => store.directory.renameAccount("google:a@example.test", "c@example.test")).toThrow(/already exists/);
    expect(() => store.directory.renameAccount("google:zz@example.test", "d@example.test")).toThrow(/unknown account/);
    expect(() => store.directory.renameAccount("google:a@example.test", "not-an-address")).toThrow(/address/);
    expect(store.directory.toJSON()).toEqual(before);
  });

  it("lets the same address be taken by another provider's rename", () => {
    const store = new Store({ seed: "s" });
    store.directory.addAccount({ provider: "google", address: "a@example.test" });
    store.directory.addAccount({ provider: "microsoft", address: "m@example.test" });
    expect(store.directory.renameAccount("microsoft:m@example.test", "a@example.test").key).toBe("microsoft:a@example.test");
  });
});

describe("Store state slots", () => {
  it("initialises a slot lazily and hands back a live handle", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.events", { init: () => ({ items: [] as string[] }) });
    slot.get().items.push("x");
    expect(slot.get().items).toEqual(["x"]);
  });

  it("refuses a slot key defined twice", () => {
    const store = new Store({ seed: "s" });
    store.defineSlot("mod.a", { init: () => 1 });
    expect(() => store.defineSlot("mod.a", { init: () => 2 })).toThrow(/already defined/);
  });

  it("re-initialises every slot, the directory and the id sequence on reset", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.n", { init: () => ({ n: 0 }) });
    slot.get().n = 5;
    store.directory.addAccount({ provider: "google", address: "a@example.test" });
    const firstToken = store.ids.token("x");
    store.reset();
    expect(slot.get().n).toBe(0);
    expect(store.directory.accounts()).toEqual([]);
    expect(store.ids.token("x")).toBe(firstToken);
  });

  it("keeps registered subject generators across a reset", () => {
    const store = new Store({ seed: "s" });
    store.directory.setSubjectGenerator("google", () => "fixed");
    store.reset();
    expect(store.directory.addAccount({ provider: "google", address: "a@example.test" }).subject).toBe("fixed");
  });

  it("can reset under a new seed", () => {
    const store = new Store({ seed: "s" });
    store.reset({ seed: "t" });
    expect(store.ids.seed).toBe("t");
  });

  it("dumps everything as JSON and loads it back", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.list", { init: () => ({ items: [] as number[] }) });
    store.directory.addTenant({ id: "t", provider: "microsoft", kind: "entra" });
    store.directory.addAccount({ provider: "microsoft", address: "a@example.test", tenant: "t", subject: "oid-1" });
    slot.get().items.push(1, 2);
    store.ids.token("x");
    const dump = JSON.parse(JSON.stringify(store.dump()));
    expect(dump).toMatchObject({
      ids: { seed: "s", counters: { x: 1 } },
      directory: { tenants: [{ id: "t" }], accounts: [{ key: "microsoft:a@example.test" }] },
      slots: { "mod.list": { items: [1, 2] } },
    });

    const other = new Store({ seed: "zzz" });
    const otherSlot = other.defineSlot("mod.list", { init: () => ({ items: [] as number[] }) });
    const heldIds = other.ids;
    other.load(dump);
    expect(other.ids).toBe(heldIds);
    expect(otherSlot.get().items).toEqual([1, 2]);
    expect(other.directory.findBySubject("microsoft", "oid-1")?.tenant).toBe("t");
    expect(other.ids.token("x")).toBe(store.ids.token("x"));
  });

  it("loads a copy, so later mutation doesn't reach the dump", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.list", { init: () => ({ items: [] as number[] }) });
    const dump = store.dump();
    store.load(dump);
    slot.get().items.push(9);
    expect((dump.slots["mod.list"] as { items: number[] }).items).toEqual([]);
  });

  it("uses a slot's own serialise and restore hooks for non-JSON values", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.map", {
      init: () => new Map<string, number>(),
      serialize: (m) => Object.fromEntries(m),
      restore: (json) => new Map(Object.entries(json as Record<string, number>)),
    });
    slot.get().set("a", 1);
    const dump = JSON.parse(JSON.stringify(store.dump()));
    expect(dump.slots["mod.map"]).toEqual({ a: 1 });
    slot.get().clear();
    store.load(dump);
    expect(slot.get().get("a")).toBe(1);
  });

  it("tells load listeners once a load has finished, with the loaded state in place", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.n", { init: () => ({ n: 0 }) });
    const seen: number[] = [];
    store.onLoad(() => seen.push(slot.get().n));
    slot.get().n = 7;
    const dump = store.dump();
    slot.get().n = 1;
    store.load(dump);
    expect(seen).toEqual([7]);
  });

  it("re-initialises a slot missing from a loaded dump and refuses an unknown one", () => {
    const store = new Store({ seed: "s" });
    const slot = store.defineSlot("mod.n", { init: () => ({ n: 0 }) });
    slot.get().n = 3;
    const base = store.dump();
    store.load({ ...base, slots: {} });
    expect(slot.get().n).toBe(0);
    expect(() => store.load({ ...base, slots: { "other.x": 1 } })).toThrow(/unknown slot other\.x/);
  });

  it("loads all or nothing: a slot whose restore throws leaves ids, directory, slots and listeners untouched", () => {
    const store = new Store({ seed: "s" });
    const good = store.defineSlot("mod.good", { init: () => ({ n: 0 }) });
    store.defineSlot("mod.picky", {
      init: () => new Map<string, number>(),
      serialize: (m) => Object.fromEntries(m),
      restore: (json) => {
        if ((json as Record<string, unknown>).poison !== undefined) throw new Error("cannot restore poison");
        return new Map(Object.entries(json as Record<string, number>));
      },
    });
    const heard: number[] = [];
    store.onLoad(() => heard.push(1));
    store.directory.addAccount({ provider: "google", address: "a@example.test" });
    good.get().n = 7;
    store.ids.token("x");
    const before = store.dump();
    const poisoned = {
      ids: { seed: "other", counters: {} },
      directory: { tenants: [], accounts: [] },
      slots: { "mod.good": { n: 99 }, "mod.picky": { poison: 1 } },
    };
    expect(() => store.load(poisoned)).toThrow(/poison/);
    expect(store.dump()).toEqual(before);
    expect(good.get().n).toBe(7);
    expect(heard).toEqual([]);
  });
});
