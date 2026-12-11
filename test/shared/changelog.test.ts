import { describe, expect, it, vi } from "vitest";
import {
  createChangeLog,
  createFake,
  decodeToken,
  defineModule,
  encodeToken,
  PageTokenError,
  SyncTokenError,
  type ChangeLog,
  type Json,
} from "../../src/index.ts";

function setup(options: Parameters<typeof createChangeLog>[2] = {}) {
  const logs: ChangeLog[] = [];
  const mod = defineModule({
    name: "cal",
    setup(ctx) {
      logs.push(createChangeLog(ctx, "events", options));
      logs.push(createChangeLog(ctx, "other"));
    },
  });
  const fake = createFake({ seed: "s", modules: [mod] });
  return { fake, log: logs[0]!, other: logs[1]! };
}

function reasonOf(fn: () => unknown): string {
  try {
    fn();
  } catch (err) {
    if (err instanceof SyncTokenError) return err.reason;
    throw err;
  }
  throw new Error("did not throw");
}

describe("tokens", () => {
  it("round-trips JSON through an opaque URL-safe string", () => {
    const value: Json = { a: 1, b: ["x", null], c: "é/+=?&" };
    const token = encodeToken(value);
    expect(token).toMatch(/^[A-Za-z0-9_-]+$/);
    expect(decodeToken(token)).toEqual(value);
  });

  it("decodes garbage to undefined", () => {
    expect(decodeToken("")).toBeUndefined();
    expect(decodeToken("!!!")).toBeUndefined();
    expect(decodeToken(encodeToken("x").slice(0, -2) + "~")).toBeUndefined();
  });
});

describe("change log", () => {
  it("numbers changes per collection, independently", () => {
    const { log } = setup();
    expect(log.record("c1", "e1", "create").seq).toBe(1);
    expect(log.record("c1", "e2", "create").seq).toBe(2);
    expect(log.record("c2", "e1", "create").seq).toBe(1);
    expect(log.lastSeq("c1")).toBe(2);
    expect(log.lastSeq("never")).toBe(0);
  });

  it("returns each changed id once, latest change wins, in change order, flagging creations", () => {
    const { log } = setup();
    log.record("c", "keep", "create");
    const token = log.token("c");
    log.record("c", "a", "create");
    log.record("c", "b", "create");
    log.record("c", "a", "update");
    log.record("c", "keep", "update");
    log.record("c", "b", "delete");
    const { changes, seq } = log.changesSince("c", token);
    expect(changes.map((c) => [c.id, c.kind, c.created])).toEqual([
      ["a", "update", true],
      ["keep", "update", false],
      ["b", "delete", true],
    ]);
    expect(seq).toBe(6);
  });

  it("carries a context in its tokens", () => {
    const { log } = setup();
    const token = log.token("c", { window: ["2026-01-05", "2026-01-12"] });
    expect(log.changesSince("c", token).context).toEqual({ window: ["2026-01-05", "2026-01-12"] });
  });

  it("refuses malformed, foreign, invalidated, expired and future tokens with a reason", () => {
    const { log, other } = setup({ retain: 2 });
    const t0 = log.token("c");
    expect(reasonOf(() => log.changesSince("c", "garbage"))).toBe("malformed");
    expect(reasonOf(() => log.changesSince("c", encodeToken({ k: "page" })))).toBe("malformed");
    expect(reasonOf(() => log.changesSince("d", t0))).toBe("foreign");
    expect(reasonOf(() => other.changesSince("c", t0))).toBe("foreign");
    // Three changes with retain 2: the oldest falls out, so t0 can't be served.
    log.record("c", "a", "create");
    log.record("c", "b", "create");
    log.record("c", "c", "create");
    expect(reasonOf(() => log.changesSince("c", t0))).toBe("expired");
    const t3 = log.token("c");
    expect(log.changesSince("c", t3).changes).toEqual([]);
    log.invalidate("c");
    expect(reasonOf(() => log.changesSince("c", t3))).toBe("invalidated");
    const fresh = log.token("c");
    expect(log.changesSince("c", fresh).changes).toEqual([]);
    expect(log.lastSeq("c")).toBe(3);
  });

  it("refuses a token minted before a reset (it's ahead of the new log)", async () => {
    const { fake, log } = setup();
    log.record("c", "a", "create");
    const token = log.token("c");
    fake.reset();
    expect(reasonOf(() => log.changesSince("c", token))).toBe("invalidated");
  });

  it("refuses a pre-reset token once the new log has reached its sequence (a different history)", () => {
    const { fake, log } = setup();
    log.record("c", "a", "create");
    const token = log.token("c");
    fake.reset();
    log.record("c", "z", "create");
    log.record("c", "y", "create");
    expect(reasonOf(() => log.changesSince("c", token))).toBe("invalidated");
  });

  it("refuses a token from another snapshot's history at the same sequence", () => {
    const { fake, log } = setup();
    const empty = fake.store.dump();
    log.record("c", "a", "create");
    const token = log.token("c");
    fake.store.load(empty);
    fake.clock.advance(1000);
    log.record("c", "a", "update");
    log.record("c", "b", "create");
    expect(reasonOf(() => log.changesSince("c", token))).toBe("invalidated");
  });

  it("reads an untouched collection without changing the store (no state, no id draws)", () => {
    const { fake, log } = setup();
    const before = JSON.stringify(fake.store.dump());
    const token = log.token("never");
    expect(log.changesSince("never", token).changes).toEqual([]);
    expect(log.lastSeq("never")).toBe(0);
    const none = { list: () => [], get: () => undefined, id: () => "" };
    const page = log.sync({ collection: "never", pageSize: 5, ...none });
    expect(page.nextSyncToken).not.toBeNull();
    expect(log.sync({ collection: "never", pageSize: 5, syncToken: page.nextSyncToken, ...none }).entries).toEqual([]);
    expect(JSON.stringify(fake.store.dump())).toBe(before);
    // A token minted before the collection existed still works after its first change.
    log.record("never", "a", "create");
    expect(log.changesSince("never", token).changes.map((c) => c.id)).toEqual(["a"]);
  });

  it("keeps serving tokens across a dump and load (snapshots)", () => {
    const { fake, log } = setup();
    log.record("c", "a", "create");
    const token = log.token("c");
    log.record("c", "b", "create");
    const dump = fake.store.dump();
    fake.reset();
    fake.store.load(dump);
    expect(log.changesSince("c", token).changes.map((c) => c.id)).toEqual(["b"]);
  });

  it("tells listeners about every change", () => {
    const { log } = setup();
    const heard = vi.fn();
    log.onRecord(heard);
    log.record("c", "a", "create");
    expect(heard).toHaveBeenCalledWith("c", expect.objectContaining({ id: "a", kind: "create", seq: 1 }));
  });

  it("refuses an unknown change kind or an empty id", () => {
    const { log } = setup();
    expect(() => log.record("c", "a", "move" as never)).toThrow(/kind/);
    expect(() => log.record("c", "", "create")).toThrow(/id/);
  });
});

describe("change log sync (full and incremental, paged)", () => {
  type Item = { id: string; title: string; day: number };

  function world() {
    const s = setup();
    const items = new Map<string, Item>();
    const put = (item: Item, kind: "create" | "update") => {
      items.set(item.id, item);
      s.log.record("c", item.id, kind);
    };
    const del = (id: string) => {
      items.delete(id);
      s.log.record("c", id, "delete");
    };
    const inWindow = (item: Item, ctx: Json | null) => {
      const w = (ctx as { from: number; to: number } | null) ?? { from: -Infinity, to: Infinity };
      return item.day >= w.from && item.day < w.to;
    };
    const sync = (args: { syncToken?: string | null; pageToken?: string | null; context?: Json; pageSize?: number }) =>
      s.log.sync<Item>({
        collection: "c",
        pageSize: args.pageSize ?? 2,
        ...(args.syncToken !== undefined ? { syncToken: args.syncToken } : {}),
        ...(args.pageToken !== undefined ? { pageToken: args.pageToken } : {}),
        ...(args.context !== undefined ? { context: args.context } : {}),
        list: (ctx) => [...items.values()].filter((i) => inWindow(i, ctx)).sort((a, b) => a.day - b.day),
        get: (id, ctx) => {
          const i = items.get(id);
          return i && inWindow(i, ctx) ? i : undefined;
        },
        id: (i) => i.id,
      });
    return { ...s, items, put, del, sync };
  }

  it("pages a full sync and hands the sync token out on the last page only", () => {
    const w = world();
    for (const [id, day] of [["a", 1], ["b", 2], ["c", 3]] as const) w.put({ id, title: id, day }, "create");
    const p1 = w.sync({});
    expect(p1.full).toBe(true);
    expect(p1.entries.map((e) => e.id)).toEqual(["a", "b"]);
    expect(p1.nextSyncToken).toBeNull();
    expect(p1.nextPageToken).not.toBeNull();
    const p2 = w.sync({ pageToken: p1.nextPageToken });
    expect(p2.entries.map((e) => e.id)).toEqual(["c"]);
    expect(p2.nextPageToken).toBeNull();
    expect(p2.nextSyncToken).not.toBeNull();
    expect(p2.entries[0]).toMatchObject({ kind: "item", item: { id: "c" } });
  });

  it("pins the sync point at the first page: a change made while paging comes in the next incremental", () => {
    const w = world();
    for (const [id, day] of [["a", 1], ["b", 2], ["c", 3]] as const) w.put({ id, title: id, day }, "create");
    const p1 = w.sync({});
    w.put({ id: "a", title: "a2", day: 1 }, "update");
    const p2 = w.sync({ pageToken: p1.nextPageToken });
    const inc = w.sync({ syncToken: p2.nextSyncToken });
    expect(inc.full).toBe(false);
    expect(inc.entries).toEqual([{ kind: "item", id: "a", item: { id: "a", title: "a2", day: 1 }, change: expect.objectContaining({ kind: "update" }) }]);
  });

  it("reports deletions, and items gone from the token's context, as removed", () => {
    const w = world();
    w.put({ id: "a", title: "a", day: 1 }, "create");
    w.put({ id: "b", title: "b", day: 2 }, "create");
    const full = w.sync({ context: { from: 0, to: 5 }, pageSize: 10 });
    expect(full.context).toEqual({ from: 0, to: 5 });
    w.del("a");
    w.put({ id: "b", title: "b", day: 9 }, "update"); // moved out of the window
    w.put({ id: "n", title: "n", day: 3 }, "create");
    // The token's context wins over a context passed again (or a different one).
    const inc = w.sync({ syncToken: full.nextSyncToken, context: { from: 100, to: 200 }, pageSize: 10 });
    expect(inc.context).toEqual({ from: 0, to: 5 });
    expect(inc.entries.map((e) => [e.id, e.kind])).toEqual([
      ["a", "removed"],
      ["b", "removed"],
      ["n", "item"],
    ]);
    expect(inc.nextSyncToken).not.toBeNull();
    expect(w.sync({ syncToken: inc.nextSyncToken }).entries).toEqual([]);
  });

  it("pages an incremental sync too", () => {
    const w = world();
    const t = w.log.token("c");
    for (const [id, day] of [["a", 1], ["b", 2], ["c", 3]] as const) w.put({ id, title: id, day }, "create");
    const p1 = w.sync({ syncToken: t });
    expect(p1.entries.map((e) => e.id)).toEqual(["a", "b"]);
    expect(p1.nextSyncToken).toBeNull();
    const p2 = w.sync({ pageToken: p1.nextPageToken });
    expect(p2.entries.map((e) => e.id)).toEqual(["c"]);
    expect(p2.nextSyncToken).not.toBeNull();
  });

  it("refuses a bad page token, and one from another collection", () => {
    const w = world();
    w.put({ id: "a", title: "a", day: 1 }, "create");
    w.put({ id: "b", title: "b", day: 2 }, "create");
    w.put({ id: "c", title: "c", day: 3 }, "create");
    expect(() => w.sync({ pageToken: "garbage" })).toThrow(PageTokenError);
    expect(() => w.sync({ pageToken: w.log.token("c") })).toThrow(PageTokenError);
    const p1 = w.sync({});
    expect(() =>
      w.log.sync({ collection: "elsewhere", pageSize: 2, pageToken: p1.nextPageToken, list: () => [], get: () => undefined, id: () => "" }),
    ).toThrow(PageTokenError);
  });

  it("refuses a page token once the collection was invalidated mid-paging", () => {
    const w = world();
    for (const [id, day] of [["a", 1], ["b", 2], ["c", 3]] as const) w.put({ id, title: id, day }, "create");
    const p1 = w.sync({});
    w.log.invalidate("c");
    expect(reasonOf(() => w.sync({ pageToken: p1.nextPageToken }))).toBe("invalidated");
  });

  it("refuses an incremental page token whose sync point is ahead of the log (minted before a reset)", () => {
    const w = world();
    const t = w.log.token("c");
    for (const [id, day] of [["a", 1], ["b", 2], ["c", 3]] as const) w.put({ id, title: id, day }, "create");
    const p1 = w.sync({ syncToken: t });
    w.fake.reset();
    w.items.clear();
    w.log.token("c"); // same seed: the collection comes back with the same epoch
    w.put({ id: "z", title: "z", day: 1 }, "create");
    expect(reasonOf(() => w.sync({ pageToken: p1.nextPageToken }))).toBe("invalidated");
  });

  it("pages a full sync by cursor: a delete between pages doesn't skip an unchanged item", () => {
    const w = world();
    for (const [id, day] of [["a", 1], ["b", 2], ["c", 3], ["d", 4]] as const) w.put({ id, title: id, day }, "create");
    const p1 = w.sync({});
    expect(p1.entries.map((e) => e.id)).toEqual(["a", "b"]);
    w.del("a");
    const p2 = w.sync({ pageToken: p1.nextPageToken });
    expect(p2.entries.map((e) => e.id)).toEqual(["c", "d"]);
    // The deletion is the next incremental's news.
    expect(w.sync({ syncToken: p2.nextSyncToken }).entries.map((e) => [e.id, e.kind])).toEqual([["a", "removed"]]);
  });

  it("orders a full sync by the sort key, then id, whatever order list() returns", () => {
    const w = world();
    for (const [id, day] of [["x", 2], ["b", 1], ["a", 2]] as const) w.put({ id, title: id, day }, "create");
    const page = w.log.sync<Item>({
      collection: "c",
      pageSize: 10,
      list: () => [...w.items.values()],
      get: (id) => w.items.get(id),
      id: (i) => i.id,
      sortKey: (i) => i.day,
    });
    expect(page.entries.map((e) => e.id)).toEqual(["b", "a", "x"]);
  });

  it("refuses a page size below one", () => {
    const w = world();
    expect(() => w.sync({ pageSize: 0 })).toThrow(/pageSize/);
  });
});
