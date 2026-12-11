import { describe, expect, it } from "vitest";
import { ALICE, call, googleError, insert, ok, setup, timed, token, type Json } from "./helpers.ts";

const list = (fake: Parameters<typeof call>[0], t: string, query: Record<string, string | string[]> = {}) =>
  ok(call(fake, t, "GET", "/calendars/primary/events", { query }));

async function three(fake: Parameters<typeof call>[0], t: string): Promise<Json[]> {
  return [
    await insert(fake, t, timed("B", "2026-01-07T11:00:00Z", "2026-01-07T12:00:00Z", { extendedProperties: { private: { tag: "x", n: "1" } } })),
    await insert(fake, t, timed("A", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { extendedProperties: { private: { tag: "x", n: "2" }, shared: { s: "1" } } })),
    await insert(fake, t, timed("C", "2026-01-08T09:00:00Z", "2026-01-08T10:00:00Z", { description: "Quarterly Planning" })),
  ];
}

describe("events.list", () => {
  it("returns the collection envelope and every event", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    const body = await list(fake, a);
    expect(body).toMatchObject({
      kind: "calendar#events",
      summary: ALICE,
      timeZone: "UTC",
      accessRole: "owner",
      defaultReminders: expect.any(Array),
    });
    expect(body.etag).toMatch(/^".+"$/);
    expect(typeof body.updated).toBe("string");
    expect(typeof body.nextSyncToken).toBe("string");
    expect(body).not.toHaveProperty("nextPageToken");
    expect(body.items.map((e: Json) => e.summary).sort()).toEqual(["A", "B", "C"]);
  });

  it("filters on the window: end after timeMin, start before timeMax", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    const day = await list(fake, a, { timeMin: "2026-01-07T00:00:00Z", timeMax: "2026-01-08T00:00:00Z", singleEvents: "true" });
    expect(day.items.map((e: Json) => e.summary).sort()).toEqual(["A", "B"]);
    // Touching boundaries are outside.
    const edge = await list(fake, a, { timeMin: "2026-01-07T10:00:00Z", timeMax: "2026-01-07T11:00:00Z" });
    expect(edge.items).toEqual([]);
    const offset = await list(fake, a, { timeMin: "2026-01-07T20:30:00+11:00", timeMax: "2026-01-07T21:30:00.000+11:00" });
    expect(offset.items.map((e: Json) => e.summary)).toEqual(["A"]);
  });

  it("refuses a malformed or empty window", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const naive = await call(fake, a, "GET", "/calendars/primary/events", { query: { timeMin: "2026-01-07T00:00" } });
    expect(naive.status).toBe(400);
    expect(await naive.json()).toEqual(googleError(400, "badRequest", "Bad Request"));
    const empty = await call(fake, a, "GET", "/calendars/primary/events", {
      query: { timeMin: "2026-01-08T00:00:00Z", timeMax: "2026-01-07T00:00:00Z" },
    });
    expect(empty.status).toBe(400);
    expect(await empty.json()).toEqual(googleError(400, "timeRangeEmpty", "The specified time range is empty."));
  });

  it("orders by start time (singleEvents only) or by update time", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    const byStart = await list(fake, a, { singleEvents: "true", orderBy: "startTime" });
    expect(byStart.items.map((e: Json) => e.summary)).toEqual(["A", "B", "C"]);
    const byUpdate = await list(fake, a, { orderBy: "updated" });
    expect(byUpdate.items.map((e: Json) => e.summary)).toEqual(["B", "A", "C"]);
    const refused = await call(fake, a, "GET", "/calendars/primary/events", { query: { orderBy: "startTime" } });
    expect(refused.status).toBe(400);
    expect((await call(fake, a, "GET", "/calendars/primary/events", { query: { orderBy: "summary" } })).status).toBe(400);
  });

  it("pages with maxResults and pageToken; the sync token comes on the last page", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    const seen: string[] = [];
    let pageToken: string | undefined;
    let pages = 0;
    let last: Json = {};
    do {
      last = await list(fake, a, { maxResults: "2", singleEvents: "true", orderBy: "startTime", ...(pageToken ? { pageToken } : {}) });
      seen.push(...last.items.map((e: Json) => e.summary));
      pageToken = last.nextPageToken;
      if (pageToken) expect(last).not.toHaveProperty("nextSyncToken");
      pages++;
    } while (pageToken);
    expect(pages).toBe(2);
    expect(seen).toEqual(["A", "B", "C"]);
    expect(typeof last.nextSyncToken).toBe("string");

    expect((await call(fake, a, "GET", "/calendars/primary/events", { query: { maxResults: "0" } })).status).toBe(400);
    expect((await call(fake, a, "GET", "/calendars/primary/events", { query: { pageToken: "garbage" } })).status).toBe(400);
  });

  it("filters on extended properties (every constraint must hold)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    const tagged = await list(fake, a, { privateExtendedProperty: "tag=x" });
    expect(tagged.items.map((e: Json) => e.summary).sort()).toEqual(["A", "B"]);
    const both = await list(fake, a, { privateExtendedProperty: ["tag=x", "n=2"] });
    expect(both.items.map((e: Json) => e.summary)).toEqual(["A"]);
    const shared = await list(fake, a, { sharedExtendedProperty: "s=1" });
    expect(shared.items.map((e: Json) => e.summary)).toEqual(["A"]);
    const wrongSide = await list(fake, a, { sharedExtendedProperty: "tag=x" });
    expect(wrongSide.items).toEqual([]);
    expect((await call(fake, a, "GET", "/calendars/primary/events", { query: { privateExtendedProperty: "novalue" } })).status).toBe(400);
  });

  it("searches free text with q", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    expect((await list(fake, a, { q: "quarterly" })).items.map((e: Json) => e.summary)).toEqual(["C"]);
    expect((await list(fake, a, { q: "b" })).items.map((e: Json) => e.summary)).toEqual(["B"]);
  });

  it("hides cancelled events unless showDeleted=true", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const [b] = await three(fake, a);
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${b!.id}`), 204);
    expect((await list(fake, a, { showDeleted: "false" })).items).toHaveLength(2);
    const all = await list(fake, a, { showDeleted: "true" });
    expect(all.items).toHaveLength(3);
    expect(all.items.find((e: Json) => e.id === b!.id).status).toBe("cancelled");
  });

  it("answers a 501 for list parameters it doesn't model", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { updatedMin: "2026-01-01T00:00:00Z" } });
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ error: "fake_unimplemented", kind: "query_parameter", parameter: "updatedMin" });
  });
});

describe("partial responses (fields)", () => {
  it("keeps only the selected fields, including nested selections", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await three(fake, a);
    const body = await list(fake, a, {
      fields: "nextPageToken,nextSyncToken,items(id,summary,organizer(email),extendedProperties)",
    });
    expect(Object.keys(body).sort()).toEqual(["items", "nextSyncToken"]);
    const first = body.items.find((e: Json) => e.summary === "A");
    expect(Object.keys(first).sort()).toEqual(["extendedProperties", "id", "organizer", "summary"]);
    expect(first.organizer).toEqual({ email: ALICE });
    expect(first.extendedProperties).toEqual({ private: { tag: "x", n: "2" }, shared: { s: "1" } });
  });

  it("applies to a single event and supports a/b paths", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const got = await ok(call(fake, a, "GET", `/calendars/primary/events/${ev.id}`, { query: { fields: "id,start/dateTime" } }));
    expect(got).toEqual({ id: ev.id, start: { dateTime: "2026-01-07T09:00:00Z" } });
  });

  it("refuses a malformed selection", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { fields: "items(id" } });
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ error: { code: 400, errors: [{ reason: "invalidParameter", location: "fields" }] } });
  });
});
