import { describe, expect, it } from "vitest";
import { control, createEvent, eventBody, flush, graph, makeWorld, subBody, tokenFor, type World } from "./helpers.ts";

const START = "2026-01-07T09:00:00";
const END = "2026-01-07T10:00:00";

async function subscribe(world: World, token: string) {
  const res = await graph(world.fake, "POST", "/subscriptions", { token, body: subBody(world.fake) });
  if (res.status !== 201) throw new Error(`subscribe failed: ${res.status} ${JSON.stringify(res.body)}`);
  world.endpoint.received.length = 0;
}

const changeTypes = (world: World): string[] => world.notifications().flatMap((n: any) => n.value.map((v: any) => v.changeType));

describe("graph_no_delete_notifications", () => {
  it("is listed with what it reproduces", async () => {
    const { fake } = await makeWorld();
    const state = await control(fake, "GET", "/quirks");
    const info = state.body.available.find((q: any) => q.name === "graph_no_delete_notifications");
    expect(info).toMatchObject({ module: "graph-subscriptions", intercepts: false });
    expect(info.cites).not.toBe("");
  });

  it("sends no notification for a deletion; creates and updates still notify", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const token = await tokenFor(fake, "alice@contoso.test");
    await subscribe(world, token);
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "graph_no_delete_notifications" }] })).status).toBe(200);
    const ev = await createEvent(fake, token, eventBody("Planning", START, END));
    await graph(fake, "PATCH", `/me/events/${ev.id}`, { token, body: { subject: "Planning 2" } });
    expect((await graph(fake, "DELETE", `/me/events/${ev.id}`, { token })).status).toBe(204);
    await flush(fake);
    expect(changeTypes(world)).toEqual(["created", "updated"]);
    // One use per deletion, none per create or update.
    expect((await control(fake, "GET", "/quirks")).body.active[0].fired).toBe(1);
  });

  it("scopes by the watched mailbox (the delegated principal)", async () => {
    const world = await makeWorld();
    const { fake } = world;
    const alice = await tokenFor(fake, "alice@contoso.test");
    const dave = await tokenFor(fake, "dave@contoso.test");
    await subscribe(world, alice);
    await subscribe(world, dave);
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "graph_no_delete_notifications", scope: { accounts: ["dave@contoso.test"] } }] });
    const a = await createEvent(fake, alice, eventBody("A", START, END));
    const d = await createEvent(fake, dave, eventBody("D", START, END));
    await graph(fake, "DELETE", `/me/events/${a.id}`, { token: alice });
    await graph(fake, "DELETE", `/me/events/${d.id}`, { token: dave });
    await flush(fake);
    expect(changeTypes(world).sort()).toEqual(["created", "created", "deleted"]);
  });
});
