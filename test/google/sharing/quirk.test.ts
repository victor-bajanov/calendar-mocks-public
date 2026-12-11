import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, advance, call, control, events, freeBusy, insert, ok, rulePath, setQuirks, setup, share, timed, token } from "./helpers.ts";

const notFound = { errors: [{ domain: "global", reason: "notFound" }], busy: [] };
const delay = (params: unknown, extra: Record<string, unknown> = {}) => ({ quirks: [{ name: "sharing_propagation_delay", params, ...extra }] });

describe("sharing_propagation_delay", () => {
  it("is listed with what it reproduces", async () => {
    const fake = await setup();
    const state = await ok(control(fake, "GET", "/__fake/quirks"));
    expect(state.available).toContainEqual(expect.objectContaining({ name: "sharing_propagation_delay", module: "google.sharing", intercepts: false }));
  });

  it("{ms}: a new rule takes effect only once that much fake time has passed", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await setQuirks(fake, delay({ ms: 60_000 }));
    const rule = await share(fake, a, BOB, "reader");
    // The ACL itself says reader at once.
    expect(rule.role).toBe("reader");
    expect((await ok(call(fake, a, "GET", rulePath("primary", `user:${BOB}`)))).role).toBe("reader");
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE]).toEqual(notFound);
    expect((await call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } })).status).toBe(404);
    await advance(fake, 59_999);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    await advance(fake, 1);
    expect((await ok(call(fake, b, "GET", events(ALICE)))).accessRole).toBe("reader");
  });

  it("{calls}: the grantee's first N access checks still see the old role", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await setQuirks(fake, delay({ calls: 2 }));
    await share(fake, a, BOB, "reader");
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
  });

  it("an upgrade keeps the previous role until it propagates; a downgrade isn't delayed (that is revocation_lag)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "reader");
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    await setQuirks(fake, delay({ ms: 1000 }));
    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writer" } }));
    const entry = () => call(fake, b, "GET", `/users/me/calendarList/${encodeURIComponent(ALICE)}`).then((r) => ok(r));
    expect((await entry()).accessRole).toBe("reader");
    await advance(fake, 1000);
    expect((await entry()).accessRole).toBe("writer");
    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writerWithoutPrivateAccess" } }));
    expect((await entry()).accessRole).toBe("writerWithoutPrivateAccess");
  });

  it("a deleted rule stops at once (un-sharing lag is a different quirk)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "reader");
    await setQuirks(fake, delay({ ms: 60_000 }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
  });

  it("applies per activation: times and an account scope (the calendar owner)", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const c = await token(fake, CAROL);
    await setQuirks(fake, delay({ ms: 60_000 }, { scope: { accounts: [ALICE] }, times: 1 }));
    await share(fake, c, BOB, "reader");
    expect((await call(fake, b, "GET", events(CAROL))).status).toBe(200);
    await share(fake, a, BOB, "reader");
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    await share(fake, a, CAROL, "reader");
    expect((await call(fake, c, "GET", events(ALICE))).status).toBe(200);
  });

  it("refuses bad params", async () => {
    const fake = await setup();
    for (const params of [undefined, {}, { ms: -1 }, { calls: 0 }, { ms: 1.5 }, { seconds: 3 }]) {
      const res = await control(fake, "PUT", "/__fake/quirks", delay(params));
      expect(res.status, JSON.stringify(params)).toBe(400);
    }
    await setQuirks(fake, delay({ ms: 10, calls: 1 }));
  });

  it("a pending change survives a snapshot", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await setQuirks(fake, delay({ ms: 5000 }));
    await share(fake, a, BOB, "reader");
    const snap = fake.exportSnapshot();
    await advance(fake, 5000);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
    fake.importSnapshot(snap);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
  });
});
