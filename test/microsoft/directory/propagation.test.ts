import { describe, expect, it } from "vitest";
import { control, createEvent, eventBody, fullToken, grant, graph, makeFake, permissions } from "./helpers.ts";

const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";

async function setup() {
  const fake = await makeFake();
  const alice = await fullToken(fake, "alice@contoso.test");
  const dave = await fullToken(fake, "dave@contoso.test");
  await createEvent(fake, alice, eventBody("Alice's", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
  const read = async () => (await graph(fake, "GET", `/users/alice@contoso.test/calendarView?${WINDOW}`, { token: dave })).status;
  const advance = async (ms: number) => expect((await control(fake, "POST", "/clock", { advanceMs: ms })).status).toBe(200);
  const quirk = async (params: unknown, extra: Record<string, unknown> = {}) =>
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "sharing_propagation_delay", params, ...extra }] })).status).toBe(200);
  return { fake, alice, dave, read, advance, quirk };
}

describe("sharing_propagation_delay (Graph calendarPermissions)", () => {
  it("is listed by graph-directory with what it reproduces", async () => {
    const { fake } = await setup();
    const state = await control(fake, "GET", "/quirks");
    expect(state.body.available).toContainEqual(expect.objectContaining({ name: "sharing_propagation_delay", module: "graph-directory", intercepts: false }));
  });

  it("{ms}: a new entry reaches the grantee only once that much fake time has passed; the permission list shows it at once", async () => {
    const { fake, alice, read, advance, quirk } = await setup();
    await quirk({ ms: 60_000 });
    const entry = await grant(fake, alice, "dave@contoso.test", "read");
    expect(entry.role).toBe("read");
    expect((await permissions(fake, alice)).map((p) => p.role)).toContain("read");
    expect(await read()).toBe(403);
    await advance(59_999);
    expect(await read()).toBe(403);
    await advance(1);
    expect(await read()).toBe(200);
  });

  it("{ms}: a raised role keeps the old one until it settles", async () => {
    const { fake, alice, read, advance, quirk } = await setup();
    const entry = await grant(fake, alice, "dave@contoso.test", "limitedRead");
    await quirk({ ms: 1000 });
    const url = `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`;
    expect((await graph(fake, "PATCH", url, { token: alice, body: { role: "read" } })).body.role).toBe("read");
    expect(await read()).toBe(403);
    await advance(1000);
    expect(await read()).toBe(200);
  });

  it("{calls}: the grantee's first N access checks still see the old role", async () => {
    const { fake, alice, read, quirk } = await setup();
    await quirk({ calls: 2 });
    await grant(fake, alice, "dave@contoso.test", "read");
    expect(await read()).toBe(403);
    expect(await read()).toBe(403);
    expect(await read()).toBe(200);
  });

  it("delays getSchedule's view too (free/busy only until the raise settles)", async () => {
    const { fake, alice, dave, advance, quirk } = await setup();
    await quirk({ ms: 1000 });
    await grant(fake, alice, "dave@contoso.test", "read");
    const items = async () => {
      const res = await graph(fake, "POST", "/me/calendar/getSchedule", {
        token: dave,
        body: {
          schedules: ["alice@contoso.test"],
          startTime: { dateTime: "2026-01-07T09:00:00", timeZone: "UTC" },
          endTime: { dateTime: "2026-01-07T11:00:00", timeZone: "UTC" },
          availabilityViewInterval: 30,
        },
      });
      return res.body.value[0].scheduleItems.map((i: { subject?: string }) => i.subject ?? null);
    };
    expect(await items()).toEqual([null]);
    await advance(1000);
    expect(await items()).toEqual(["Alice's"]);
  });

  it("is scoped by the account making the change, and leaves lowering a role immediate", async () => {
    const { fake, alice, read, quirk } = await setup();
    await quirk({ ms: 60_000 }, { scope: { accounts: ["bob@fabrikam.test"] } });
    const entry = await grant(fake, alice, "dave@contoso.test", "read");
    expect(await read()).toBe(200);
    await quirk({ ms: 60_000 });
    const url = `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`;
    await graph(fake, "PATCH", url, { token: alice, body: { role: "none" } });
    expect(await read()).toBe(403);
  });

  it("keeps a pending change through a snapshot round trip", async () => {
    const { fake, alice, read, advance, quirk } = await setup();
    await quirk({ ms: 1000 });
    await grant(fake, alice, "dave@contoso.test", "read");
    const snap = await control(fake, "GET", "/snapshot");
    expect((await control(fake, "PUT", "/snapshot", snap.body)).status).toBe(200);
    expect(await read()).toBe(403);
    await advance(1000);
    expect(await read()).toBe(200);
  });

  it("refuses bad params", async () => {
    const { fake } = await setup();
    for (const params of [{ ms: -1 }, { calls: 0 }, { other: 1 }]) {
      const res = await control(fake, "PUT", "/quirks", { quirks: [{ name: "sharing_propagation_delay", params, scope: { modules: ["graph-directory"] } }] });
      expect(res.status, JSON.stringify(params)).toBe(400);
    }
  });
});
