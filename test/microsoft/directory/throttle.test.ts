import { describe, expect, it } from "vitest";
import { control, fullToken, graph, graphErrorCode, makeFake, scheduleBody } from "./helpers.ts";

const schedule = (fake: Awaited<ReturnType<typeof makeFake>>, token: string) =>
  graph(fake, "POST", "/me/calendar/getSchedule", { token, body: scheduleBody(["dave@contoso.test"]) });

describe("throttle (graph-directory)", () => {
  it("answers getSchedule with 429 TooManyRequests and Retry-After, in bursts", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "throttle", params: { n: 1, every: 2, retry_after: 4 }, scope: { modules: ["graph-directory"] } }] })).status).toBe(200);
    const first = await schedule(fake, alice);
    expect(first.status).toBe(429);
    expect(first.headers.get("retry-after")).toBe("4");
    expect(graphErrorCode(first)).toBe("TooManyRequests");
    expect((await schedule(fake, alice)).status).toBe(200);
    expect((await schedule(fake, alice)).status).toBe(429);
  });

  it("covers GET …/calendar too, and its description names every route it covers", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "throttle", scope: { modules: ["graph-directory"] } }] });
    expect((await graph(fake, "GET", "/me/calendar", { token: alice })).status).toBe(429);
    const state = await control(fake, "GET", "/quirks");
    const info = state.body.available.find((q: any) => q.name === "throttle" && q.module === "graph-directory");
    for (const route of ["getSchedule", "calendar", "calendars", "calendarPermissions", "users"]) {
      expect(info.description, route).toMatch(new RegExp(`(^|[ ,])${route}( |,)`));
    }
  });

  it("{status: 503}: ServiceNotAvailable; scoped by the token's account", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const dave = await fullToken(fake, "dave@contoso.test");
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "throttle", params: { status: 503 }, scope: { accounts: ["alice@contoso.test"] } }] });
    expect((await schedule(fake, dave)).status).toBe(200);
    const res = await schedule(fake, alice);
    expect(res.status).toBe(503);
    expect(graphErrorCode(res)).toBe("ServiceNotAvailable");
  });
});
