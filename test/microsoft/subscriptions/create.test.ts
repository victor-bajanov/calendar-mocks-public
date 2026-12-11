import { afterEach, describe, expect, it, vi } from "vitest";
import { control, echo, graph, graphErrorCode, HOOK, inMinutes, LIFECYCLE, makeWorld, SCOPE_RO, SCOPE_SHARED, subBody, tokenFor } from "./helpers.ts";

const GRAPH = "https://graph.microsoft.com/v1.0";
const PREFER = 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=250';

async function setup() {
  const world = await makeWorld();
  const token = await tokenFor(world.fake, "alice@contoso.test");
  return { ...world, token };
}

afterEach(() => {
  vi.useRealTimers();
});

describe("POST /subscriptions: the validation handshake", () => {
  it("validates the notification and lifecycle URLs, then answers 201 with Graph's subscription shape", async () => {
    const { fake, endpoint, token } = await setup();
    const body = subBody(fake);
    const res = await graph(fake, "POST", "/subscriptions", { token, body, prefer: PREFER });
    expect(res.status).toBe(201);
    expect(res.headers.get("content-type")).toMatch(/^application\/json/);
    expect(res.body).toEqual({
      "@odata.context": `${GRAPH}/$metadata#subscriptions/$entity`,
      id: expect.stringMatching(/^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/),
      resource: "/me/events",
      applicationId: "00000000-0000-0000-0000-0000000000c1",
      changeType: "created,updated,deleted",
      clientState: "secret-client-state",
      notificationUrl: HOOK,
      notificationQueryOptions: null,
      lifecycleNotificationUrl: LIFECYCLE,
      expirationDateTime: expect.stringMatching(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d\.\d{7}Z$/),
      creatorId: fake.store.directory.findAccount("microsoft", "alice@contoso.test")!.subject,
      includeResourceData: null,
      latestSupportedTlsVersion: "v1_2",
      encryptionCertificate: null,
      encryptionCertificateId: null,
      notificationUrlAppId: null,
    });
    expect(Date.parse(res.body.expirationDateTime)).toBe(Date.parse(body.expirationDateTime as string));
    // One validation request per URL, POSTed with the token in the query.
    expect(endpoint.received.map((r) => [r.method, r.url.split("?")[0]])).toEqual([
      ["POST", HOOK],
      ["POST", LIFECYCLE],
    ]);
    const v = endpoint.received[0]!;
    const tokenSent = new URL(v.url).searchParams.get("validationToken");
    expect(tokenSent).toMatch(/^Validation: Testing client application reachability for subscription Request-Id: [0-9a-f-]{36}$/);
    // Form-encoded, as Graph sends it: spaces as "+".
    expect(v.url).toMatch(/[?&]validationToken=Validation%3A\+Testing\+client\+/);
    expect(v.headers["content-type"]).toMatch(/^text\/plain/);
    expect(v.body).toBe("");
    // Journaled as the module's outbound calls.
    const out = fake.journal.query({ direction: "outbound" });
    expect(out.map((e) => [e.module, e.route, e.status])).toEqual([
      ["graph-subscriptions", "subscriptions.validate", 200],
      ["graph-subscriptions", "subscriptions.validate", 200],
    ]);
  });

  it("appends the token to a notification URL that already has a query", async () => {
    const { fake, endpoint, token } = await setup();
    const url = `${HOOK}?tenant=a&x=1`;
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { notificationUrl: url, lifecycleNotificationUrl: undefined }) });
    expect(res.status).toBe(201);
    const sent = new URL(endpoint.received[0]!.url);
    expect([sent.searchParams.get("tenant"), sent.searchParams.get("x")]).toEqual(["a", "1"]);
    expect(sent.searchParams.get("validationToken")).toMatch(/^Validation: /);
    expect(endpoint.received).toHaveLength(1);
    expect(res.body.lifecycleNotificationUrl).toBeNull();
  });

  it("refuses with 400 ValidationError when the endpoint doesn't answer 200", async () => {
    const { fake, endpoint, token } = await setup();
    endpoint.validate = () => new Response("nope", { status: 500 });
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ValidationError");
    expect(res.body.error.message).toBe("Subscription validation request failed. Notification endpoint must respond with 200 OK to validation request.");
    expect((await control(fake, "GET", "/webhooks")).body.subscriptions).toEqual([]);
  });

  it("refuses when the echo doesn't match the token exactly (e.g. re-encoded)", async () => {
    const { fake, endpoint, token } = await setup();
    endpoint.validate = (t) => echo(encodeURIComponent(t));
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ValidationError");
    expect(res.body.error.message).toBe("Subscription validation request failed. Response must exactly match validationToken query parameter.");
  });

  it("refuses an echo that isn't text/plain", async () => {
    const { fake, endpoint, token } = await setup();
    endpoint.validate = (t) => new Response(JSON.stringify(t), { status: 200, headers: { "content-type": "application/json" } });
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ValidationError");
  });

  it("refuses when the lifecycle URL fails validation even though the notification URL passed", async () => {
    const { fake, endpoint, token } = await setup();
    endpoint.validate = (t, req) => (req.url.startsWith(LIFECYCLE) ? new Response(null, { status: 404 }) : echo(t));
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ValidationError");
  });

  it("refuses when the endpoint can't be reached", async () => {
    const { fake, endpoint, token } = await setup();
    endpoint.validate = () => {
      throw new Error("connection refused");
    };
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ValidationError");
  });

  it("refuses when the endpoint doesn't answer within 10 s (real time, not the fake clock)", async () => {
    const { fake, endpoint, token } = await setup();
    vi.useFakeTimers();
    endpoint.validate = () => new Promise<Response>(() => {});
    const pending = graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    let settled = false;
    void pending.then(() => (settled = true));
    await vi.advanceTimersByTimeAsync(9_999);
    expect(settled).toBe(false);
    await vi.advanceTimersByTimeAsync(1);
    const res = await pending;
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ValidationError");
    expect(res.body.error.message).toBe("Subscription validation request timeout.");
  });
});

describe("POST /subscriptions: the request", () => {
  it("needs a Graph bearer", async () => {
    const { fake } = await makeWorld();
    const res = await graph(fake, "POST", "/subscriptions", { body: subBody(fake) });
    expect(res.status).toBe(401);
    expect(graphErrorCode(res)).toBe("InvalidAuthenticationToken");
  });

  it("needs a calendar read scope for an events resource", async () => {
    const { fake } = await makeWorld();
    const mailOnly = await tokenFor(fake, "alice@contoso.test", "openid https://graph.microsoft.com/Mail.Send");
    const res = await graph(fake, "POST", "/subscriptions", { token: mailOnly, body: subBody(fake) });
    expect(res.status).toBe(403);
    expect(graphErrorCode(res)).toBe("ExtensionError");
    const ro = await tokenFor(fake, "alice@contoso.test", SCOPE_RO);
    expect((await graph(fake, "POST", "/subscriptions", { token: ro, body: subBody(fake) })).status).toBe(201);
  });

  it.each([
    ["/me/events"],
    ["me/events"],
    ["me/calendar/events"],
    ["/users/alice@contoso.test/events"],
    ["users/AL@contoso.test/events"],
  ])("accepts resource %s", async (resource) => {
    const { fake, token } = await setup();
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { resource }) });
    expect(res.status).toBe(201);
    expect(res.body.resource).toBe(resource);
  });

  it("accepts a user's object id in the resource", async () => {
    const { fake, token } = await setup();
    const oid = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!.subject;
    expect((await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { resource: `users/${oid}/events` }) })).status).toBe(201);
  });

  it("refuses a resource it can't watch with 400 InvalidRequest, and a not-modelled one with 501", async () => {
    const { fake, token } = await setup();
    const bad = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { resource: "me/nonsense" }) });
    expect(bad.status).toBe(400);
    expect(graphErrorCode(bad)).toBe("InvalidRequest");
    const other = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { resource: "me/calendars/AAMkAD123=/events" }) });
    expect(other.status).toBe(501);
    const mail = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { resource: "me/messages" }) });
    expect(mail.status).toBe(501);
  });

  it("refuses an unknown user, and another user's calendar without access", async () => {
    const { fake, token } = await setup();
    const unknown = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { resource: "users/zed@contoso.test/events" }) });
    expect(unknown.status).toBe(404);
    expect(graphErrorCode(unknown)).toBe("ErrorInvalidUser");
    const shared = await tokenFor(fake, "alice@contoso.test", SCOPE_SHARED);
    const other = await graph(fake, "POST", "/subscriptions", { token: shared, body: subBody(fake, { resource: "users/dave@contoso.test/events" }) });
    expect(other.status).toBe(403);
    expect(graphErrorCode(other)).toBe("ErrorAccessDenied");
  });

  it("lets a delegate with a .Shared scope and access subscribe to the owner's events", async () => {
    const { fake } = await makeWorld();
    const plain = await tokenFor(fake, "dave@contoso.test");
    const shared = await tokenFor(fake, "dave@contoso.test", "openid https://graph.microsoft.com/Calendars.ReadWrite.Shared");
    const body = subBody(fake, { resource: "users/alice@contoso.test/events" });
    const noShared = await graph(fake, "POST", "/subscriptions", { token: plain, body });
    expect(noShared.status).toBe(403);
    const ok = await graph(fake, "POST", "/subscriptions", { token: shared, body });
    expect(ok.status).toBe(201);
    expect(ok.body.creatorId).toBe(fake.store.directory.findAccount("microsoft", "dave@contoso.test")!.subject);
  });

  it.each([
    ["changeType", undefined],
    ["changeType", "created,moved"],
    ["changeType", ""],
    ["notificationUrl", undefined],
    ["notificationUrl", "not a url"],
    ["notificationUrl", "http://hooks.example.com/graph"],
    ["notificationUrl", "ftp://127.0.0.1/graph"],
    ["lifecycleNotificationUrl", "http://hooks.example.com/life"],
    ["resource", undefined],
    ["expirationDateTime", undefined],
    ["expirationDateTime", "tomorrow"],
    ["clientState", "x".repeat(129)],
    ["clientState", 7],
    ["latestSupportedTlsVersion", "v2_0"],
  ])("refuses %s = %j with 400 and makes no outbound call", async (field, value) => {
    const { fake, endpoint, token } = await setup();
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { [field]: value }) });
    expect(res.status).toBe(400);
    expect(endpoint.received).toEqual([]);
  });

  it("accepts https anywhere and http only on a loopback host", async () => {
    const { fake, endpoint, token } = await setup();
    const res = await graph(fake, "POST", "/subscriptions", {
      token,
      body: subBody(fake, { notificationUrl: "https://hooks.example.com/graph", lifecycleNotificationUrl: "http://localhost:9300/life" }),
    });
    expect(res.status).toBe(201);
    expect(endpoint.received.map((r) => r.url.split("?")[0])).toEqual(["https://hooks.example.com/graph", "http://localhost:9300/life"]);
  });

  it("caps expirationDateTime at 4230 minutes on the fake clock and refuses one in the past", async () => {
    const { fake } = await makeWorld();
    fake.clock.advance(3 * 24 * 3600_000);
    const token = await tokenFor(fake, "alice@contoso.test");
    const tooLong = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { expirationDateTime: inMinutes(fake, 4231) }) });
    expect(tooLong.status).toBe(400);
    expect(graphErrorCode(tooLong)).toBe("InvalidRequest");
    expect(tooLong.body.error.message).toBe("Subscription expiration can only be 4230 minutes in the future.");
    const past = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { expirationDateTime: inMinutes(fake, -1) }) });
    expect(past.status).toBe(400);
    expect(graphErrorCode(past)).toBe("InvalidRequest");
    const max = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { expirationDateTime: inMinutes(fake, 4230) }) });
    expect(max.status).toBe(201);
  });

  it("refuses a body that isn't JSON, and answers 501 for fields it doesn't model", async () => {
    const { fake, token } = await setup();
    const notJson = await graph(fake, "POST", "/subscriptions", { token, body: "{" });
    expect(notJson.status).toBe(400);
    const rich = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { includeResourceData: true }) });
    expect(rich.status).toBe(501);
    const extra = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { encryptionCertificate: "x" }) });
    expect(extra.status).toBe(501);
    const plain = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { includeResourceData: false, latestSupportedTlsVersion: "v1_3" }) });
    expect(plain.status).toBe(201);
    expect(plain.body.latestSupportedTlsVersion).toBe("v1_3");
  });
});

describe("the subscription_refused quirk", () => {
  it("refuses creation with 403 ExtensionError before any handshake, scoped to the watched mailbox", async () => {
    const { fake, endpoint, token } = await setup();
    const q = await control(fake, "PUT", "/quirks", { quirks: [{ name: "subscription_refused", scope: { accounts: ["alice@contoso.test"] } }] });
    expect(q.status).toBe(200);
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(403);
    expect(graphErrorCode(res)).toBe("ExtensionError");
    expect(res.body.error.message).toMatch(/^Operation: Create; Exception: \[Status Code: Forbidden/);
    expect(endpoint.received).toEqual([]);
    const daveToken = await tokenFor(fake, "dave@contoso.test");
    expect((await graph(fake, "POST", "/subscriptions", { token: daveToken, body: subBody(fake) })).status).toBe(201);
  });

  it("takes {status, code} and can target delegated subscriptions only by route", async () => {
    const { fake } = await makeWorld();
    await control(fake, "PUT", "/quirks", {
      quirks: [{ name: "subscription_refused", params: { status: 400, code: "ErrorAccessDenied" }, scope: { routes: ["graph-subscriptions/subscriptions.create/delegated"] } }],
    });
    const alice = await tokenFor(fake, "alice@contoso.test");
    expect((await graph(fake, "POST", "/subscriptions", { token: alice, body: subBody(fake) })).status).toBe(201);
    const dave = await tokenFor(fake, "dave@contoso.test", "openid https://graph.microsoft.com/Calendars.ReadWrite.Shared");
    const res = await graph(fake, "POST", "/subscriptions", { token: dave, body: subBody(fake, { resource: "users/alice@contoso.test/events" }) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ErrorAccessDenied");
  });

  it("refuses bad params", async () => {
    const { fake } = await makeWorld();
    for (const params of [{ status: 500 }, { code: "" }, { other: 1 }]) {
      const res = await control(fake, "PUT", "/quirks", { quirks: [{ name: "subscription_refused", params }] });
      expect(res.status, JSON.stringify(params)).toBe(400);
    }
  });
});

describe("graph_subscription_refused (the catalogue's name for subscription_refused)", () => {
  it("is listed by graph-subscriptions and refuses creation exactly as subscription_refused does", async () => {
    const { fake, endpoint, token } = await setup();
    const available = (await control(fake, "GET", "/quirks")).body.available;
    expect(available).toContainEqual(expect.objectContaining({ name: "graph_subscription_refused", module: "graph-subscriptions" }));
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "graph_subscription_refused", times: 1 }] })).status).toBe(200);
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(403);
    expect(graphErrorCode(res)).toBe("ExtensionError");
    expect(endpoint.received).toEqual([]);
    expect((await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) })).status).toBe(201);
  });

  it("takes the same params, refusing bad ones", async () => {
    const { fake, token } = await setup();
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "graph_subscription_refused", params: { status: 400, code: "ErrorAccessDenied" } }] });
    const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ErrorAccessDenied");
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "graph_subscription_refused", params: { status: 500 } }] })).status).toBe(400);
  });
});
