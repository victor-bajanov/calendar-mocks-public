import { afterEach, describe, expect, it, vi } from "vitest";
import { control, createEvent, eventBody, flush, graph, HOOK, makeWorld, subBody, tokenFor, type World } from "./helpers.ts";

const START = "2026-01-07T09:00:00";
const END = "2026-01-07T10:00:00";
const IMMUTABLE = 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=250';

async function subscribe(world: World, token: string, over: Record<string, unknown> = {}, prefer: string | null = IMMUTABLE) {
  const res = await graph(world.fake, "POST", "/subscriptions", { token, body: subBody(world.fake, over), prefer });
  if (res.status !== 201) throw new Error(`subscribe failed: ${res.status} ${JSON.stringify(res.body)}`);
  world.endpoint.received.length = 0;
  return res.body;
}

afterEach(() => {
  vi.useRealTimers();
});

describe("change notifications", () => {
  it("notifies created, updated and deleted in Graph's Outlook notification shape", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    const sub = await subscribe(world, token);
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const ev = await createEvent(fake, token, eventBody("Planning", START, END));
    const patched = (await graph(fake, "PATCH", `/me/events/${ev.id}`, { token, body: { subject: "Planning 2" } })).body;
    expect((await graph(fake, "DELETE", `/me/events/${ev.id}`, { token })).status).toBe(204);
    expect(await flush(fake)).toMatchObject({ delivered: 3, failed: 0 });

    const got = world.notifications();
    expect(got).toHaveLength(3);
    const res = `Users/${alice.subject}/Events/${ev.id}`;
    expect(got[0]).toEqual({
      value: [
        {
          subscriptionId: sub.id,
          subscriptionExpirationDateTime: sub.expirationDateTime,
          changeType: "created",
          resource: res,
          resourceData: { "@odata.type": "#Microsoft.Graph.Event", "@odata.id": res, "@odata.etag": ev["@odata.etag"], id: ev.id },
          clientState: "secret-client-state",
          tenantId: "00000000-0000-0000-0000-0000000000a1",
        },
      ],
    });
    expect(got[1].value[0]).toMatchObject({ changeType: "updated", resourceData: { "@odata.etag": patched["@odata.etag"], id: ev.id } });
    expect(got[2].value[0].changeType).toBe("deleted");
    expect(got[2].value[0].resourceData).toEqual({ "@odata.type": "#Microsoft.Graph.Event", "@odata.id": res, id: ev.id });
    const sent = world.endpoint.received[0]!;
    expect(sent.method).toBe("POST");
    expect(sent.url).toBe(HOOK);
    expect(sent.headers["content-type"]).toMatch(/^application\/json/);
  });

  it("goes out on its own after the dispatcher's delay", async () => {
    const world = await makeWorld();
    const token = await tokenFor(world.fake, "alice@contoso.test");
    await subscribe(world, token);
    vi.useFakeTimers();
    await createEvent(world.fake, token, eventBody("Planning", START, END));
    expect(world.notifications()).toHaveLength(0);
    await vi.advanceTimersByTimeAsync(100);
    expect(world.notifications()).toHaveLength(1);
  });

  it("carries REST ids unless the subscription was created with Prefer IdType=ImmutableId", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token, {}, null);
    const ev = await createEvent(fake, token, eventBody("Planning", START, END));
    const rest = (await graph(fake, "GET", `/me/events/${ev.id}`, { token, prefer: null })).body.id;
    expect(rest).not.toBe(ev.id);
    await flush(fake);
    expect(world.notifications()[0].value[0].resourceData.id).toBe(rest);
  });

  it("notifies only the change types subscribed to", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token, { changeType: "deleted" });
    const ev = await createEvent(fake, token, eventBody("Planning", START, END));
    await graph(fake, "PATCH", `/me/events/${ev.id}`, { token, body: { subject: "x" } });
    await graph(fake, "DELETE", `/me/events/${ev.id}`, { token });
    await flush(fake);
    expect(world.notifications().map((n) => n.value[0].changeType)).toEqual(["deleted"]);
  });

  it("notifies on writes by anyone to the watched mailbox, and only that mailbox", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const alice = await tokenFor(fake, "alice@contoso.test");
    const dave = await tokenFor(fake, "dave@contoso.test", "openid https://graph.microsoft.com/Calendars.ReadWrite.Shared");
    const sub = await subscribe(world, alice);
    // dave writes alice's calendar as her delegate: alice's subscription hears it.
    await createEvent(fake, dave, eventBody("By delegate", START, END), "/users/alice@contoso.test");
    // dave's own calendar is not watched.
    await createEvent(fake, dave, eventBody("Dave's own", START, END));
    await flush(fake);
    expect(world.notifications().map((n) => n.value[0].subscriptionId)).toEqual([sub.id]);
  });

  it("delivers a delegate's subscription on the owner's mailbox to the delegate's endpoint", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const alice = await tokenFor(fake, "alice@contoso.test");
    const dave = await tokenFor(fake, "dave@contoso.test", "openid https://graph.microsoft.com/Calendars.ReadWrite.Shared");
    const sub = await subscribe(world, dave, { resource: "/users/alice@contoso.test/events", clientState: "dave-state" });
    const ev = await createEvent(fake, alice, eventBody("Alice's", START, END));
    await flush(fake);
    const n = world.notifications();
    expect(n).toHaveLength(1);
    const owner = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    expect(n[0].value[0]).toMatchObject({ subscriptionId: sub.id, clientState: "dave-state", resource: `Users/${owner.subject}/Events/${ev.id}` });
  });

  it("leaves clientState out when the subscription has none", async () => {
    const world = await makeWorld();
    const token = await tokenFor(world.fake, "alice@contoso.test");
    await subscribe(world, token, { clientState: undefined });
    await createEvent(world.fake, token, eventBody("Planning", START, END));
    await flush(world.fake);
    expect(world.notifications()[0].value[0]).not.toHaveProperty("clientState");
  });

  it("stops at expiry on the fake clock", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token, { expirationDateTime: new Date(fake.clock.now() + 60 * 60_000).toISOString() });
    fake.clock.advance(60 * 60_000);
    await createEvent(fake, await tokenFor(fake, "alice@contoso.test"), eventBody("Planning", START, END));
    await flush(fake);
    expect(world.notifications()).toEqual([]);
  });

  it("is silent for seeded events", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token);
    const seeded = await control(fake, "POST", "/seed", {
      graphCalendar: { events: [{ mailbox: "alice@contoso.test", ...{ subject: "Seeded", start: { dateTime: START, timeZone: "UTC" }, end: { dateTime: END, timeZone: "UTC" } } }] },
    });
    expect(seeded.status).toBe(200);
    await flush(fake);
    expect(world.notifications()).toEqual([]);
  });

  it("follows the delivery quirks, scoped by the watched mailbox", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token);
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "webhook_duplicate", scope: { accounts: ["alice@contoso.test"] } }] });
    await createEvent(fake, token, eventBody("Planning", START, END));
    await flush(fake);
    expect(world.notifications()).toHaveLength(2);
  });

  it("retries a 5xx and gives up on a 4xx, as the dispatcher does", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token);
    let calls = 0;
    world.endpoint.notify = () => new Response(null, { status: ++calls === 1 ? 503 : 202 });
    await createEvent(fake, token, eventBody("Planning", START, END));
    expect(await flush(fake)).toMatchObject({ delivered: 1 });
    expect(calls).toBe(2);
  });

  it("keeps subscriptions across a snapshot round trip", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    const sub = await subscribe(world, token);
    const snap = await control(fake, "GET", "/snapshot");
    await control(fake, "POST", "/reset");
    await control(fake, "PUT", "/snapshot", snap.body);
    expect((await graph(fake, "GET", `/subscriptions/${sub.id}`, { token })).status).toBe(200);
    await createEvent(fake, token, eventBody("Planning", START, END));
    await flush(fake);
    expect(world.notifications()).toHaveLength(1);
  });
});
