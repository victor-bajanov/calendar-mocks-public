import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { createFake, defineModule, googleCalendarData, type Fake, type FetchLike } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { googleCalendar, type CalendarRole } from "../../../src/google/calendar/index.ts";
import { googleChannels } from "../../../src/google/channels/index.ts";
import { ALICE, BOB, SCOPES, START, advance, call, control, googleError, insert, ok, seed, timed, token, type Json } from "../calendar/helpers.ts";

const HOOK = "http://127.0.0.1:9999/v1/hook";
const DAY_MS = 86_400_000;

interface Received {
  url: string;
  method: string;
  headers: Record<string, string>;
  body: string;
}

interface World {
  fake: Fake;
  received: Received[];
  respond: { status: number };
}

/** Alice and Bob; `share` grants Alice a role on Bob's calendar (a stand-in for a sharing module). */
async function world(options: { share?: CalendarRole } = {}): Promise<World> {
  const w = { received: [], respond: { status: 200 } } as unknown as World;
  const outbound: FetchLike = async (input, init) => {
    const req = new Request(input, init);
    w.received.push({ url: req.url, method: req.method, headers: Object.fromEntries(req.headers), body: await req.text() });
    return new Response(null, { status: w.respond.status });
  };
  const modules = [googleOAuth, googleCalendar, googleChannels];
  if (options.share !== undefined) {
    const role = options.share;
    modules.push(
      defineModule({
        name: "test.sharing",
        setup(ctx) {
          const data = googleCalendarData(ctx);
          data.addAccessRule((viewer, calendar) => (viewer.address === ALICE && data.calendarId(calendar) === BOB ? role : null));
        },
      }),
    );
  }
  w.fake = createFake({ seed: "g4", clock: { realNow: () => START, startAt: START }, modules, outbound });
  await seed(w.fake, {
    googleOAuth: {
      clients: [{ clientId: "client-web", clientSecret: "secret-web", type: "web", redirectUris: ["https://app.example.test/cb"] }],
      accounts: [{ email: ALICE }, { email: BOB }],
    },
  });
  return w;
}

async function flush(fake: Fake): Promise<Json> {
  return ok(control(fake, "POST", "/__fake/webhooks/flush", {}));
}

/** Flushes and returns what arrived since the last call. */
async function deliveries(w: World): Promise<Received[]> {
  await flush(w.fake);
  return w.received.splice(0);
}

function watch(fake: Fake, accessToken: string, body: Json, calendarId = "primary"): Promise<Response> {
  return call(fake, accessToken, "POST", `/calendars/${encodeURIComponent(calendarId)}/events/watch`, { body });
}

function stop(fake: Fake, accessToken: string, body: Json): Promise<Response> {
  return call(fake, accessToken, "POST", "/channels/stop", { body });
}

const channel = (id: string, extra: Json = {}): Json => ({ id, type: "web_hook", address: HOOK, token: `tok-${id}`, ...extra });

/** The Google push headers of a delivery (lower-case names). */
function goog(r: Received): Record<string, string> {
  return Object.fromEntries(Object.entries(r.headers).filter(([k]) => k.startsWith("x-goog-")));
}

describe("events.watch", () => {
  it("creates a channel and answers Google's channel resource with a 7-day default expiry", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    const body = await ok(watch(fake, a, channel("chan-1")));
    expect(body).toEqual({
      kind: "api#channel",
      id: "chan-1",
      resourceId: expect.stringMatching(/^[A-Za-z0-9_-]{20,}$/),
      resourceUri: "https://www.googleapis.com/calendar/v3/calendars/primary/events?alt=json",
      token: "tok-chan-1",
      expiration: String(START + 7 * DAY_MS),
    });
  });

  it("omits token when none is set and accepts the 'webhook' type spelling", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    const body = await ok(watch(fake, a, { id: "chan-1", type: "webhook", address: HOOK }));
    expect(body).not.toHaveProperty("token");
  });

  it("gives every channel on one calendar the same resourceId, and other calendars their own", async () => {
    const { fake } = await world({ share: "reader" });
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const one = await ok(watch(fake, a, channel("chan-1")));
    const two = await ok(watch(fake, a, channel("chan-2"), ALICE));
    const bobs = await ok(watch(fake, b, channel("chan-3")));
    const shared = await ok(watch(fake, a, channel("chan-4"), BOB));
    expect(two.resourceId).toBe(one.resourceId);
    expect(two.resourceUri).toBe(`https://www.googleapis.com/calendar/v3/calendars/${encodeURIComponent(ALICE)}/events?alt=json`);
    expect(bobs.resourceId).not.toBe(one.resourceId);
    expect(shared.resourceId).toBe(bobs.resourceId);
  });

  it("takes params.ttl in seconds, capped at Google's maximum", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    expect((await ok(watch(fake, a, channel("short", { params: { ttl: "3600" } })))).expiration).toBe(String(START + 3_600_000));
    expect((await ok(watch(fake, a, channel("long", { params: { ttl: String(365 * 86_400) } })))).expiration).toBe(String(START + 30 * DAY_MS));
    expect((await ok(watch(fake, a, channel("expiry", { expiration: String(START + DAY_MS) })))).expiration).toBe(String(START + DAY_MS));
    for (const ttl of ["0", "-5", "1.5", "soon", 3600]) {
      const res = await watch(fake, a, channel(`bad-${String(ttl)}`, { params: { ttl } }));
      expect(res.status, String(ttl)).toBe(400);
    }
    const past = await watch(fake, a, channel("past", { expiration: String(START - 1) }));
    expect(past.status).toBe(400);
  });

  it("refuses a missing or reused channel id, an unknown type and a bad token", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    await ok(watch(fake, a, channel("chan-1")));
    const reused = await watch(fake, a, channel("chan-1"));
    expect(reused.status).toBe(400);
    expect(await reused.json()).toMatchObject({ error: { code: 400, errors: [{ reason: "channelIdNotUnique" }] } });
    for (const body of [
      { type: "web_hook", address: HOOK },
      { id: "", type: "web_hook", address: HOOK },
      { id: "has space", type: "web_hook", address: HOOK },
      { id: "x".repeat(65), type: "web_hook", address: HOOK },
      { id: "chan-2", address: HOOK },
      { id: "chan-2", type: "email", address: HOOK },
      { id: "chan-2", type: "web_hook" },
      { id: "chan-2", type: "web_hook", address: HOOK, token: "t".repeat(257) },
    ]) {
      const res = await watch(fake, a, body);
      expect(res.status, JSON.stringify(body)).toBe(400);
      expect(((await res.json()) as Json).error.code).toBe(400);
    }
  });

  it("needs an https address, except plain http to a loopback host (the local consumer)", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    for (const [i, address] of ["http://127.0.0.1:8000/hook", "http://localhost:8000/hook", "http://[::1]:8000/hook", "https://hooks.example.test/x"].entries()) {
      expect((await watch(fake, a, channel(`ok-${i}`, { address }))).status, address).toBe(200);
    }
    for (const address of ["http://hooks.example.test/x", "ftp://127.0.0.1/x", "not a url"]) {
      const res = await watch(fake, a, channel("refused", { address }));
      expect(res.status, address).toBe(400);
      expect(await res.json()).toMatchObject({ error: { errors: [{ reason: "push.webhookUrlNotHttps" }] } });
    }
  });

  it("refuses loopback http too under the push_https_only quirk", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    await ok(control(fake, "PUT", "/__fake/quirks", { quirks: [{ name: "push_https_only" }] }));
    const res = await watch(fake, a, channel("chan-1"));
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ error: { errors: [{ reason: "push.webhookUrlNotHttps" }] } });
    expect((await watch(fake, a, channel("chan-2", { address: "https://hooks.example.test/x" }))).status).toBe(200);
  });

  it("answers 501 for an unmodelled body field or channel parameter", async () => {
    const { fake } = await world();
    const a = await token(fake, ALICE);
    const field = await watch(fake, a, channel("chan-1", { payload: true }));
    expect(field.status).toBe(501);
    expect(await field.json()).toMatchObject({ error: "fake_unimplemented", kind: "body_field", field: "payload" });
    expect((await watch(fake, a, channel("chan-2", { params: { ttl: "60", other: "x" } }))).status).toBe(501);
  });

  it("needs a calendar read scope and read access to the calendar", async () => {
    const { fake } = await world({ share: "freeBusyReader" });
    expect((await watch(fake, null as unknown as string, channel("x"))).status).toBe(401);
    const gmail = await token(fake, ALICE, [SCOPES.gmailSend]);
    expect((await watch(fake, gmail, channel("x"))).status).toBe(403);
    for (const [i, scope] of [SCOPES.readonly, SCOPES.eventsReadonly, SCOPES.events, SCOPES.eventsOwned].entries()) {
      const t = await token(fake, ALICE, [scope]);
      expect((await watch(fake, t, channel(`own-${i}`))).status, scope).toBe(200);
    }
    const a = await token(fake, ALICE);
    const hidden = await watch(fake, a, channel("bob"), BOB);
    expect(hidden.status).toBe(404);
    expect(await hidden.json()).toEqual(googleError(404, "notFound", "Not Found"));
    expect((await watch(fake, a, channel("nobody"), "nobody@example.test")).status).toBe(404);
  });

  it("lets a reader of another calendar watch it, but calendar.events.owned only reaches the caller's own", async () => {
    const { fake } = await world({ share: "reader" });
    expect((await watch(fake, await token(fake, ALICE), channel("bob"), BOB)).status).toBe(200);
    const owned = await token(fake, ALICE, [SCOPES.eventsOwned]);
    expect((await watch(fake, owned, channel("bob-owned"), BOB)).status).toBe(404);
  });
});

describe("push delivery", () => {
  it("sends the initial sync message: Google's headers, message number 1, empty body", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1")));
    const [sync, ...rest] = await deliveries(w);
    expect(rest).toEqual([]);
    expect(sync!.url).toBe(HOOK);
    expect(sync!.method).toBe("POST");
    expect(sync!.body).toBe("");
    expect(goog(sync!)).toEqual({
      "x-goog-channel-id": "chan-1",
      "x-goog-channel-token": "tok-chan-1",
      "x-goog-channel-expiration": new Date(START + 7 * DAY_MS).toUTCString(),
      "x-goog-resource-id": ch.resourceId,
      "x-goog-resource-uri": ch.resourceUri,
      "x-goog-resource-state": "sync",
      "x-goog-message-number": "1",
    });
  });

  it("omits the channel token header when the channel has none", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    await ok(watch(w.fake, a, { id: "chan-1", type: "web_hook", address: HOOK }));
    const [sync] = await deliveries(w);
    expect(sync!.headers).not.toHaveProperty("x-goog-channel-token");
  });

  it("sends exists on every change to the watched calendar, with a rising message number", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    await ok(watch(w.fake, a, channel("chan-1")));
    await deliveries(w);
    const ev = await insert(w.fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const created = await deliveries(w);
    await ok(call(w.fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { summary: "y" } }));
    const patched = await deliveries(w);
    await ok(call(w.fake, a, "DELETE", `/calendars/primary/events/${ev.id}`), 204);
    const removed = await deliveries(w);
    const all = [...created, ...patched, ...removed];
    expect(all.map((r) => r.headers["x-goog-resource-state"])).toEqual(["exists", "exists", "exists"]);
    expect(all.map((r) => r.headers["x-goog-message-number"])).toEqual(["2", "3", "4"]);
    expect(all.every((r) => r.headers["x-goog-channel-id"] === "chan-1" && r.body === "")).toBe(true);
  });

  it("coalesces a burst of changes into one pending notification per channel", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    await ok(watch(w.fake, a, channel("chan-1")));
    await deliveries(w);
    for (let i = 0; i < 3; i++) await insert(w.fake, a, timed(`e${i}`, "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const burst = await deliveries(w);
    expect(burst.map((r) => [r.headers["x-goog-resource-state"], r.headers["x-goog-message-number"]])).toEqual([["exists", "2"]]);
  });

  it("notifies on another account's write and on seeded events, and every channel on that calendar", async () => {
    const w = await world({ share: "writer" });
    const a = await token(w.fake, ALICE);
    const b = await token(w.fake, BOB);
    await ok(watch(w.fake, b, channel("bob-own")));
    await ok(watch(w.fake, a, channel("alice-on-bob"), BOB));
    await ok(watch(w.fake, a, channel("alice-own")));
    await deliveries(w);
    await insert(w.fake, a, timed("by alice", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"), BOB);
    const byAlice = await deliveries(w);
    expect(byAlice.map((r) => r.headers["x-goog-channel-id"]).sort()).toEqual(["alice-on-bob", "bob-own"]);
    await seed(w.fake, {
      googleCalendar: { events: [{ calendar: BOB, summary: "seeded", start: { dateTime: "2026-01-08T09:00:00Z" }, end: { dateTime: "2026-01-08T10:00:00Z" } }] },
    });
    const seeded = await deliveries(w);
    expect(seeded.map((r) => r.headers["x-goog-channel-id"]).sort()).toEqual(["alice-on-bob", "bob-own"]);
    expect(seeded.every((r) => r.headers["x-goog-resource-state"] === "exists")).toBe(true);
  });

  it("stays quiet about changes to other calendars", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const b = await token(w.fake, BOB);
    await ok(watch(w.fake, a, channel("chan-1")));
    await deliveries(w);
    await insert(w.fake, b, timed("bob's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect(await deliveries(w)).toEqual([]);
  });

  it("goes through the F2 delivery quirks (a duplicate repeats the message number)", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    await ok(control(w.fake, "PUT", "/__fake/quirks", { quirks: [{ name: "webhook_duplicate", scope: { routes: ["google.channels/*"] } }] }));
    await ok(watch(w.fake, a, channel("chan-1")));
    const sync = await deliveries(w);
    expect(sync.map((r) => r.headers["x-goog-message-number"])).toEqual(["1", "1"]);
  });

  it("stops delivering once the channel expires on the fake clock", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1", { params: { ttl: "1800" } })));
    await deliveries(w);
    await advance(w.fake, 1_799_999);
    await insert(w.fake, a, timed("before", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect((await deliveries(w)).map((r) => r.headers["x-goog-resource-state"])).toEqual(["exists"]);
    await advance(w.fake, 1);
    const fresh = await token(w.fake, ALICE);
    await insert(w.fake, fresh, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect(await deliveries(w)).toEqual([]);
    // An expired channel is gone: its id can be reused and it can't be stopped.
    expect((await stop(w.fake, fresh, { id: "chan-1", resourceId: ch.resourceId })).status).toBe(404);
    expect((await watch(w.fake, fresh, channel("chan-1"))).status).toBe(200);
  });

  it("keeps channels and resource ids across a snapshot export and import", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1")));
    await deliveries(w);
    const snap = await ok(control(w.fake, "GET", "/__fake/snapshot"));
    await ok(control(w.fake, "POST", "/__fake/reset", {}));
    await ok(control(w.fake, "PUT", "/__fake/snapshot", snap));
    const a2 = await token(w.fake, ALICE);
    await insert(w.fake, a2, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const after = await deliveries(w);
    expect(after.map((r) => [r.headers["x-goog-resource-id"], r.headers["x-goog-message-number"]])).toEqual([[ch.resourceId, "2"]]);
    expect((await ok(watch(w.fake, a2, channel("chan-2")))).resourceId).toBe(ch.resourceId);
  });
});

describe("channels.stop", () => {
  it("stops a channel (204, no body) so nothing more is delivered, and a second stop is 404", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1")));
    await deliveries(w);
    const res = await stop(w.fake, a, { id: "chan-1", resourceId: ch.resourceId });
    expect(res.status).toBe(204);
    expect(await res.text()).toBe("");
    await insert(w.fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect(await deliveries(w)).toEqual([]);
    const again = await stop(w.fake, a, { id: "chan-1", resourceId: ch.resourceId });
    expect(again.status).toBe(404);
    expect(await again.json()).toMatchObject({ error: { code: 404, errors: [{ reason: "notFound" }] } });
  });

  it("drops a notification still pending when the channel is stopped", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1")));
    await ok(stop(w.fake, a, { id: "chan-1", resourceId: ch.resourceId }), 204);
    expect(await deliveries(w)).toEqual([]);
  });

  it("never hands a stopped channel's pending notification to a new channel that reuses its id", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1")));
    await deliveries(w);
    await insert(w.fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await ok(stop(w.fake, a, { id: "chan-1", resourceId: ch.resourceId }), 204);
    await ok(watch(w.fake, a, channel("chan-1", { token: "second" })));
    const after = await deliveries(w);
    expect(after.map((r) => [r.headers["x-goog-resource-state"], r.headers["x-goog-channel-token"], r.headers["x-goog-message-number"]])).toEqual([
      ["sync", "second", "1"],
    ]);
  });

  it("is 404 for an unknown id, a wrong resourceId, or another account's token", async () => {
    const w = await world({ share: "reader" });
    const a = await token(w.fake, ALICE);
    const b = await token(w.fake, BOB);
    const ch = await ok(watch(w.fake, a, channel("chan-1"), BOB));
    expect((await stop(w.fake, a, { id: "nope", resourceId: ch.resourceId })).status).toBe(404);
    expect((await stop(w.fake, a, { id: "chan-1", resourceId: "other" })).status).toBe(404);
    // Bob owns the calendar, but Alice armed the channel.
    expect((await stop(w.fake, b, { id: "chan-1", resourceId: ch.resourceId })).status).toBe(404);
    // Alice again, but through another OAuth client (Google scopes channels to the project).
    await seed(w.fake, { googleOAuth: { clients: [{ clientId: "client-two", clientSecret: "s2", type: "web", redirectUris: ["https://two.example.test/cb"] }] } });
    const other = await ok(control(w.fake, "POST", "/__fake/google/oauth/grants", { address: ALICE, clientId: "client-two", scopes: [SCOPES.calendar] }));
    expect((await stop(w.fake, other.access_token, { id: "chan-1", resourceId: ch.resourceId })).status).toBe(404);
    expect((await stop(w.fake, a, { id: "chan-1", resourceId: ch.resourceId })).status).toBe(204);
  });

  it("validates the body and needs a calendar scope", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    expect((await stop(w.fake, a, { resourceId: "r" })).status).toBe(400);
    expect((await stop(w.fake, a, { id: "chan-1" })).status).toBe(400);
    expect((await stop(w.fake, a, { id: "chan-1", resourceId: "r", wat: 1 })).status).toBe(501);
    expect((await stop(w.fake, null as unknown as string, { id: "chan-1", resourceId: "r" })).status).toBe(401);
    const gmail = await token(w.fake, ALICE, [SCOPES.gmailSend]);
    expect((await stop(w.fake, gmail, { id: "chan-1", resourceId: "r" })).status).toBe(403);
  });

  it("accepts the channel resource fields a client echoes back", async () => {
    const w = await world();
    const a = await token(w.fake, ALICE);
    const ch = await ok(watch(w.fake, a, channel("chan-1")));
    expect((await stop(w.fake, a, { ...ch })).status).toBe(204);
  });
});

describe("package", () => {
  it("is exported from the entry point", () => {
    expect(pkg.googleChannels.name).toBe("google.channels");
    expect(pkg.GOOGLE_CHANNEL_DEFAULT_TTL_S).toBe(604_800);
    expect(pkg.GOOGLE_CHANNEL_MAX_TTL_S).toBe(2_592_000);
  });
});
