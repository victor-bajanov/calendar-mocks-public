import { describe, expect, it } from "vitest";
import { Journal, type JournalRecord } from "../../src/core/journal.ts";

function rec(over: Partial<JournalRecord> = {}): JournalRecord {
  return {
    direction: "inbound",
    at: "2026-01-06T10:00:00.000Z",
    atMs: Date.UTC(2026, 0, 6, 10),
    caller: "app",
    method: "GET",
    url: "https://api.example.test/v1/things",
    host: "api.example.test",
    path: "/v1/things",
    module: "mod",
    route: "things.list",
    status: 200,
    requestHeaders: {},
    requestBody: null,
    responseHeaders: {},
    responseBody: "{}",
    unimplemented: null,
    error: null,
    ...over,
  };
}

describe("Journal", () => {
  it("numbers entries from 1 and returns them in order", () => {
    const j = new Journal();
    expect(j.record(rec()).seq).toBe(1);
    expect(j.record(rec({ method: "POST" })).seq).toBe(2);
    expect(j.query().map((e) => [e.seq, e.method])).toEqual([
      [1, "GET"],
      [2, "POST"],
    ]);
    expect(j.lastSeq).toBe(2);
  });

  it("filters on every field it offers, combined with AND", () => {
    const j = new Journal();
    j.record(rec({ caller: "app", method: "GET", path: "/v1/things" }));
    j.record(rec({ caller: "tester", method: "GET", path: "/v1/things/1" }));
    j.record(rec({ caller: "app", method: "POST", path: "/v1/other", module: "m2", route: "other.create", status: 201 }));
    j.record(rec({ host: "b.example.test", route: null, module: null, status: 501 }));
    const seqs = (q: Parameters<Journal["query"]>[0]) => j.query(q).map((e) => e.seq);
    expect(seqs({ caller: "app" })).toEqual([1, 3, 4]);
    expect(seqs({ method: "post" })).toEqual([3]);
    expect(seqs({ path: "/v1/things" })).toEqual([1, 4]);
    expect(seqs({ pathPrefix: "/v1/things" })).toEqual([1, 2, 4]);
    expect(seqs({ host: "B.example.test" })).toEqual([4]);
    expect(seqs({ module: "m2" })).toEqual([3]);
    expect(seqs({ route: "other.create" })).toEqual([3]);
    expect(seqs({ status: 501 })).toEqual([4]);
    expect(seqs({ caller: "app", method: "GET" })).toEqual([1, 4]);
    expect(seqs({ unimplemented: true })).toEqual([]);
    expect(seqs({ direction: "inbound" })).toEqual([1, 2, 3, 4]);
    expect(seqs({ direction: "outbound" })).toEqual([]);
  });

  it("returns only entries after a cursor, up to a limit", () => {
    const j = new Journal();
    for (let i = 0; i < 5; i++) j.record(rec());
    expect(j.query({ since: 2 }).map((e) => e.seq)).toEqual([3, 4, 5]);
    expect(j.query({ since: 2, limit: 2 }).map((e) => e.seq)).toEqual([3, 4]);
  });

  it("finds the requests the fake refused as unimplemented", () => {
    const j = new Journal();
    j.record(rec());
    j.record(rec({ status: 501, unimplemented: { kind: "endpoint", what: "endpoint GET x/y" } }));
    expect(j.query({ unimplemented: true }).map((e) => e.seq)).toEqual([2]);
  });

  it("finds every fault: 501s, handler crashes and failed outbound calls, not deliberate error statuses", () => {
    const j = new Journal();
    j.record(rec());
    j.record(rec({ status: 501, unimplemented: { kind: "endpoint", what: "endpoint GET x/y" } }));
    j.record(rec({ status: 500, error: "kaboom" }));
    j.record(rec({ direction: "outbound", status: 0, error: "connection refused" }));
    j.record(rec({ status: 503 })); // a modelled refusal (a throttle), not a fault
    j.record(rec({ status: 404 }));
    expect(j.query({ fault: true }).map((e) => e.seq)).toEqual([2, 3, 4]);
    expect(j.query({ fault: false }).map((e) => e.seq)).toEqual([1, 5, 6]);
  });

  it("keeps numbering across a clear, so an old cursor never re-reads", () => {
    const j = new Journal();
    j.record(rec());
    j.record(rec());
    j.clear();
    expect(j.query()).toEqual([]);
    expect(j.record(rec()).seq).toBe(3);
  });

  it("hands out copies, so a caller can't rewrite history", () => {
    const j = new Journal();
    j.record(rec());
    const [first] = j.query();
    first!.status = 999;
    expect(j.query()[0]!.status).toBe(200);
  });
});
