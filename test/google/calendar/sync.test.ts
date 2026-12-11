import { describe, expect, it } from "vitest";
import { ALICE, BOB, call, googleError, insert, ok, setup, timed, token, type Json } from "./helpers.ts";

const FULL_SYNC_REQUIRED = googleError(410, "fullSyncRequired", "Sync token is no longer valid, a full sync is required.");

async function syncAll(fake: Parameters<typeof call>[0], t: string, syncToken: string, maxResults = "250"): Promise<{ items: Json[]; next: string }> {
  const items: Json[] = [];
  let pageToken: string | undefined;
  for (;;) {
    const body = await ok(
      call(fake, t, "GET", "/calendars/primary/events", {
        query: { syncToken, showDeleted: "true", maxResults, ...(pageToken ? { pageToken } : {}) },
      }),
    );
    items.push(...body.items);
    pageToken = body.nextPageToken;
    if (!pageToken) return { items, next: body.nextSyncToken };
  }
}

describe("incremental sync (syncToken)", () => {
  it("returns what changed since the token, deletions as cancelled", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const kept = await insert(fake, a, timed("kept", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const moved = await insert(fake, a, timed("moved", "2026-01-07T11:00:00Z", "2026-01-07T12:00:00Z"));
    const gone = await insert(fake, a, timed("gone", "2026-01-07T13:00:00Z", "2026-01-07T14:00:00Z"));
    const full = await ok(
      call(fake, a, "GET", "/calendars/primary/events", {
        query: { timeMin: "2026-01-05T00:00:00Z", timeMax: "2026-01-12T00:00:00Z", singleEvents: "true", showDeleted: "false" },
      }),
    );
    expect(full.items).toHaveLength(3);

    const none = await syncAll(fake, a, full.nextSyncToken);
    expect(none.items).toEqual([]);
    expect(typeof none.next).toBe("string");

    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${moved.id}`, { body: { start: { dateTime: "2026-01-20T11:00:00Z" }, end: { dateTime: "2026-01-20T12:00:00Z" } } }));
    await ok(call(fake, a, "DELETE", `/calendars/primary/events/${gone.id}`), 204);
    const added = await insert(fake, a, timed("added", "2026-01-08T09:00:00Z", "2026-01-08T10:00:00Z"));

    const delta = await syncAll(fake, a, full.nextSyncToken);
    expect(delta.items.map((e) => [e.id, e.status])).toEqual([
      [moved.id, "confirmed"],
      [gone.id, "cancelled"],
      [added.id, "confirmed"],
    ]);
    // An event moved out of the first round's window still comes back (the
    // fake answers the superset).
    expect(delta.items[0]!.start).toEqual({ dateTime: "2026-01-20T11:00:00Z" });
    expect(delta.items.map((e) => e.id)).not.toContain(kept.id);

    // The new token starts after these changes.
    expect((await syncAll(fake, a, delta.next)).items).toEqual([]);
  });

  it("pages an incremental round", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const first = await ok(call(fake, a, "GET", "/calendars/primary/events"));
    for (const s of ["one", "two", "three"]) await insert(fake, a, timed(s, "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const paged = await syncAll(fake, a, first.nextSyncToken, "1");
    expect(paged.items.map((e) => e.summary)).toEqual(["one", "two", "three"]);
  });

  it("answers 410 fullSyncRequired for a token it can't serve", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    for (const bad of ["garbage", "AAAA"]) {
      const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: bad } });
      expect(res.status).toBe(410);
      expect(await res.json()).toEqual(FULL_SYNC_REQUIRED);
    }
    const bobs = await ok(call(fake, b, "GET", "/calendars/primary/events"));
    const foreign = await call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: bobs.nextSyncToken } });
    expect(foreign.status).toBe(410);
  });

  it("answers 410 after a reset made the token stale", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const full = await ok(call(fake, a, "GET", "/calendars/primary/events"));
    fake.reset();
    const fake2 = fake;
    const { seed } = await import("./helpers.ts");
    await seed(fake2, {
      googleOAuth: {
        clients: [{ clientId: "client-web", clientSecret: "s", type: "web", redirectUris: ["https://app.example.test/cb"] }],
        accounts: [{ email: ALICE }],
      },
    });
    const a2 = await token(fake2, ALICE);
    const res = await call(fake2, a2, "GET", "/calendars/primary/events", { query: { syncToken: full.nextSyncToken } });
    expect(res.status).toBe(410);
  });

  it("refuses parameters Google won't combine with a sync token", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const full = await ok(call(fake, a, "GET", "/calendars/primary/events"));
    const combos: Record<string, string>[] = [
      { timeMin: "2026-01-01T00:00:00Z" },
      { timeMax: "2026-01-01T00:00:00Z" },
      { orderBy: "updated" },
      { q: "x" },
      { privateExtendedProperty: "a=b" },
      { sharedExtendedProperty: "a=b" },
      { showDeleted: "false" },
    ];
    for (const extra of combos) {
      const res = await call(fake, a, "GET", "/calendars/primary/events", { query: { syncToken: full.nextSyncToken, ...extra } });
      expect(res.status, JSON.stringify(extra)).toBe(400);
      expect(await res.json()).toMatchObject({ error: { code: 400, errors: [{ reason: "invalid" }] } });
    }
  });
});
