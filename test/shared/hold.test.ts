/**
 * `hold_until_n {n, maxHoldMs?}`: calendar reads are answered only once `n`
 * matching reads are waiting (or after `maxHoldMs` real ms), so concurrent
 * readers are certain to overlap.
 */
import { describe, expect, it } from "vitest";
import { ALICE, call, control, insert, ok, setup, timed, token } from "../google/calendar/helpers.ts";
import { control as graphControl, eventBody, graph, makeFake, tokenFor } from "../microsoft/graph-calendar/helpers.ts";
import { fullToken, makeFake as makeDirectoryFake } from "../microsoft/directory/helpers.ts";

const WEEK = { timeMin: "2026-01-05T00:00:00Z", timeMax: "2026-01-12T00:00:00Z", singleEvents: "true" };

/** Resolves to "pending" if `p` hasn't settled within `ms` real ms. */
async function settledWithin<T>(p: Promise<T>, ms: number): Promise<T | "pending"> {
  return Promise.race([p, new Promise<"pending">((r) => setTimeout(() => r("pending"), ms))]);
}

describe("hold_until_n", () => {
  it("holds a Google events read until a second one is waiting, then answers both", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await insert(fake, a, timed("Planning", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect((await control(fake, "PUT", "/__fake/quirks", { quirks: [{ name: "hold_until_n", params: { n: 2, maxHoldMs: 10_000 } }] })).status).toBe(200);
    const first = call(fake, a, "GET", "/calendars/primary/events", { query: WEEK });
    expect(await settledWithin(first, 50)).toBe("pending");
    const second = call(fake, a, "GET", "/calendars/primary/events", { query: WEEK });
    const [r1, r2] = await Promise.all([first, second]);
    expect((await ok(r1)).items).toHaveLength(1);
    expect((await ok(r2)).items).toHaveLength(1);
  });

  it("answers a lone read after maxHoldMs, and never holds a write", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    expect((await control(fake, "PUT", "/__fake/quirks", { quirks: [{ name: "hold_until_n", params: { n: 3, maxHoldMs: 40 } }] })).status).toBe(200);
    const write = insert(fake, a, timed("Planning", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect(await settledWithin(write, 30)).not.toBe("pending");
    const started = performance.now();
    const lone = await call(fake, a, "GET", "/calendars/primary/events", { query: WEEK });
    expect(lone.status).toBe(200);
    expect(performance.now() - started).toBeGreaterThanOrEqual(35);
  });

  it("holds Google freeBusy queries too", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    expect((await control(fake, "PUT", "/__fake/quirks", { quirks: [{ name: "hold_until_n", params: { n: 2 } }] })).status).toBe(200);
    const fb = () => call(fake, a, "POST", "/freeBusy", { body: { timeMin: WEEK.timeMin, timeMax: WEEK.timeMax, items: [{ id: ALICE }] } });
    const first = fb();
    expect(await settledWithin(first, 50)).toBe("pending");
    const [r1, r2] = await Promise.all([first, fb()]);
    expect([r1.status, r2.status]).toEqual([200, 200]);
  });

  it("holds Graph calendarView reads", async () => {
    const fake = await makeFake();
    const t = await tokenFor(fake, "alice@contoso.test");
    await graph(fake, "POST", "/me/events", { token: t, body: eventBody("Planning", "2026-01-07T09:00:00", "2026-01-07T10:00:00") });
    expect((await graphControl(fake, "PUT", "/quirks", { quirks: [{ name: "hold_until_n", params: { n: 2 } }] })).status).toBe(200);
    const view = () => graph(fake, "GET", "/me/calendarView?startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z", { token: t });
    const first = view();
    expect(await settledWithin(first, 50)).toBe("pending");
    const [r1, r2] = await Promise.all([first, view()]);
    expect([r1.body.value.length, r2.body.value.length]).toEqual([1, 1]);
  });

  it("holds Graph getSchedule reads, counting per module: a calendarView never completes a getSchedule's n", async () => {
    const fake = await makeDirectoryFake();
    const t = await fullToken(fake, "alice@contoso.test");
    expect((await graphControl(fake, "PUT", "/quirks", { quirks: [{ name: "hold_until_n", params: { n: 2, maxHoldMs: 400 } }] })).status).toBe(200);
    const schedule = () =>
      graph(fake, "POST", "/me/calendar/getSchedule", {
        token: t,
        prefer: null,
        body: {
          schedules: ["dave@contoso.test"],
          startTime: { dateTime: "2026-01-07T08:00:00.000Z", timeZone: "UTC" },
          endTime: { dateTime: "2026-01-07T11:00:00.000Z", timeZone: "UTC" },
          availabilityViewInterval: 30,
        },
      });
    const view = () => graph(fake, "GET", "/me/calendarView?startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z", { token: t });
    const first = schedule();
    const other = view();
    expect(await settledWithin(first, 50)).toBe("pending");
    expect(await settledWithin(other, 1)).toBe("pending");
    const [r1, r2] = await Promise.all([first, schedule()]);
    expect([r1.status, r2.status]).toEqual([200, 200]);
    expect(await settledWithin(other, 1)).toBe("pending");
    expect((await other).status).toBe(200);
  });

  it.each([[{}], [{ n: 1 }], [{ n: 2.5 }], [{ n: 2, maxHoldMs: 0 }], [{ n: 2, colour: "red" }]])("refuses params %j", async (params) => {
    const fake = await setup();
    expect((await control(fake, "PUT", "/__fake/quirks", { quirks: [{ name: "hold_until_n", params }] })).status).toBe(400);
  });
});
