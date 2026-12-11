import { describe, expect, it } from "vitest";
import { control, createEvent, echo, eventBody, flush, graph, graphErrorCode, HOOK, inMinutes, LIFECYCLE, makeWorld, subBody, tokenFor, type World } from "./helpers.ts";

const PREFER = 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=250';

async function setup() {
  const world = await makeWorld();
  const token = await tokenFor(world.fake, "alice@contoso.test");
  const res = await graph(world.fake, "POST", "/subscriptions", { token, body: subBody(world.fake), prefer: PREFER });
  if (res.status !== 201) throw new Error(`subscribe failed: ${JSON.stringify(res.body)}`);
  world.endpoint.received.length = 0;
  return { ...world, token, sub: res.body };
}

const lifecycle = (world: World) => world.endpoint.received.filter((r) => r.url.startsWith(LIFECYCLE)).map((r) => JSON.parse(r.body));

describe("GET /subscriptions/{id}", () => {
  it("answers the subscription for its creator, under the same app", async () => {
    const { fake, token, sub } = await setup();
    const res = await graph(fake, "GET", `/subscriptions/${sub.id}`, { token, prefer: PREFER });
    expect(res.status).toBe(200);
    expect(res.body).toEqual(sub);
  });

  it("is 404 ResourceNotFound for an unknown id, another user's subscription and an expired one", async () => {
    const { fake, token, sub } = await setup();
    const unknown = await graph(fake, "GET", "/subscriptions/00000000-0000-0000-0000-000000000000", { token });
    expect(unknown.status).toBe(404);
    expect(graphErrorCode(unknown)).toBe("ResourceNotFound");
    const dave = await tokenFor(fake, "dave@contoso.test");
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token: dave })).status).toBe(404);
    fake.clock.advance(4201 * 60_000);
    const fresh = await tokenFor(fake, "alice@contoso.test");
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token: fresh })).status).toBe(404);
  });
});

describe("PATCH /subscriptions/{id} (renew)", () => {
  it("moves expirationDateTime on, with no handshake, and keeps delivering", async () => {
    const { fake, endpoint, token, sub } = await setup();
    fake.clock.advance(4000 * 60_000);
    const fresh = await tokenFor(fake, "alice@contoso.test");
    const next = inMinutes(fake, 4200);
    const res = await graph(fake, "PATCH", `/subscriptions/${sub.id}`, { token: fresh, body: { expirationDateTime: next }, prefer: PREFER });
    expect(res.status).toBe(200);
    expect(res.body).toEqual({ ...sub, expirationDateTime: expect.any(String) });
    expect(Date.parse(res.body.expirationDateTime)).toBe(Date.parse(next));
    expect(endpoint.received).toEqual([]);
    fake.clock.advance(1000 * 60_000);
    await createEvent(fake, await tokenFor(fake, "alice@contoso.test"), eventBody("Later", "2026-01-12T09:00:00", "2026-01-12T10:00:00"));
    await flush(fake);
    const got = endpoint.received.map((r) => JSON.parse(r.body));
    expect(got).toHaveLength(1);
    expect(got[0].value[0].subscriptionExpirationDateTime).toBe(res.body.expirationDateTime);
  });

  it("refuses an expiry past the cap or in the past, and a missing one", async () => {
    const { fake, token, sub } = await setup();
    for (const body of [{ expirationDateTime: inMinutes(fake, 4231) }, { expirationDateTime: inMinutes(fake, -5) }, {}]) {
      const res = await graph(fake, "PATCH", `/subscriptions/${sub.id}`, { token, body });
      expect(res.status, JSON.stringify(body)).toBe(400);
      expect(graphErrorCode(res)).toBe("InvalidRequest");
    }
  });

  it("validates a new notificationUrl before taking it", async () => {
    const { fake, endpoint, token, sub } = await setup();
    const moved = "http://127.0.0.1:9300/webhook/moved";
    endpoint.validate = () => new Response(null, { status: 500 });
    const refused = await graph(fake, "PATCH", `/subscriptions/${sub.id}`, { token, body: { notificationUrl: moved } });
    expect(refused.status).toBe(400);
    expect(graphErrorCode(refused)).toBe("ValidationError");
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token })).body.notificationUrl).toBe(HOOK);
    endpoint.validate = (t) => echo(t);
    const ok = await graph(fake, "PATCH", `/subscriptions/${sub.id}`, { token, body: { notificationUrl: moved } });
    expect(ok.status).toBe(200);
    expect(ok.body.notificationUrl).toBe(moved);
    endpoint.received.length = 0;
    await createEvent(fake, token, eventBody("Planning", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    await flush(fake);
    expect(endpoint.received.map((r) => r.url)).toEqual([moved]);
  });

  it("answers 501 for a field it doesn't model and 404 for an unknown or expired subscription", async () => {
    const { fake, token, sub } = await setup();
    expect((await graph(fake, "PATCH", `/subscriptions/${sub.id}`, { token, body: { changeType: "created" } })).status).toBe(501);
    expect((await graph(fake, "PATCH", "/subscriptions/nope", { token, body: { expirationDateTime: inMinutes(fake, 60) } })).status).toBe(404);
    fake.clock.advance(4201 * 60_000);
    const fresh = await tokenFor(fake, "alice@contoso.test");
    const res = await graph(fake, "PATCH", `/subscriptions/${sub.id}`, { token: fresh, body: { expirationDateTime: inMinutes(fake, 60) } });
    expect(res.status).toBe(404);
  });
});

describe("DELETE /subscriptions/{id}", () => {
  it("answers 204, stops delivery, and is 404 the second time", async () => {
    const { fake, endpoint, token, sub } = await setup();
    const del = await graph(fake, "DELETE", `/subscriptions/${sub.id}`, { token, prefer: PREFER });
    expect(del.status).toBe(204);
    expect(del.body).toBeNull();
    await createEvent(fake, token, eventBody("Planning", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    await flush(fake);
    expect(endpoint.received).toEqual([]);
    const again = await graph(fake, "DELETE", `/subscriptions/${sub.id}`, { token });
    expect(again.status).toBe(404);
    expect(graphErrorCode(again)).toBe("ResourceNotFound");
  });

  it("skips a notification already queued when the subscription is deleted", async () => {
    const { fake, endpoint, token, sub } = await setup();
    await createEvent(fake, token, eventBody("Planning", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    await graph(fake, "DELETE", `/subscriptions/${sub.id}`, { token });
    expect(await flush(fake)).toMatchObject({ delivered: 0, skipped: 1 });
    expect(endpoint.received).toEqual([]);
  });

  it("refuses another user's subscription", async () => {
    const { fake, token, sub } = await setup();
    const dave = await tokenFor(fake, "dave@contoso.test");
    expect((await graph(fake, "DELETE", `/subscriptions/${sub.id}`, { token: dave })).status).toBe(404);
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token })).status).toBe(200);
  });
});

describe("lifecycle notifications (control plane)", () => {
  it("sends reauthorizationRequired to the lifecycle URL and keeps the subscription", async () => {
    const world = await setup();
    const { fake, sub, token } = world;
    const res = await control(fake, "POST", "/graph/subscriptions/lifecycle", { id: sub.id, event: "reauthorizationRequired" });
    expect(res.status).toBe(200);
    await flush(fake);
    expect(lifecycle(world)).toEqual([
      {
        value: [
          {
            subscriptionId: sub.id,
            subscriptionExpirationDateTime: sub.expirationDateTime,
            tenantId: "00000000-0000-0000-0000-0000000000a1",
            clientState: "secret-client-state",
            lifecycleEvent: "reauthorizationRequired",
          },
        ],
      },
    ]);
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token })).status).toBe(200);
  });

  it("subscriptionRemoved removes the subscription and tells the lifecycle URL", async () => {
    const world = await setup();
    const { fake, sub, token } = world;
    expect((await control(fake, "POST", "/graph/subscriptions/lifecycle", { id: sub.id, event: "subscriptionRemoved" })).status).toBe(200);
    await flush(fake);
    expect(lifecycle(world).map((n) => n.value[0].lifecycleEvent)).toEqual(["subscriptionRemoved"]);
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token })).status).toBe(404);
  });

  it("sends missed too, and refuses an unknown event, an unknown id and a subscription without a lifecycle URL", async () => {
    const world = await setup();
    const { fake, sub, token } = world;
    expect((await control(fake, "POST", "/graph/subscriptions/lifecycle", { id: sub.id, event: "missed" })).status).toBe(200);
    expect((await control(fake, "POST", "/graph/subscriptions/lifecycle", { id: sub.id, event: "exploded" })).status).toBe(400);
    expect((await control(fake, "POST", "/graph/subscriptions/lifecycle", { id: "nope", event: "missed" })).status).toBe(404);
    const plain = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake, { lifecycleNotificationUrl: undefined }) });
    expect((await control(fake, "POST", "/graph/subscriptions/lifecycle", { id: plain.body.id, event: "missed" })).status).toBe(409);
  });
});
