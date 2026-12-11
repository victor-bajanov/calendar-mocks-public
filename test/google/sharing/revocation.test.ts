import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, acl, advance, call, control, events, freeBusy, insert, ok, rulePath, setQuirks, setup, share, timed, token } from "./helpers.ts";

const notFound = { errors: [{ domain: "global", reason: "notFound" }], busy: [] };
const lag = (params: unknown, extra: Record<string, unknown> = {}) => ({ quirks: [{ name: "revocation_lag", params, ...extra }] });
const entryPath = `/users/me/calendarList/${encodeURIComponent(ALICE)}`;

describe("revocation_lag", () => {
  it("is listed with what it reproduces", async () => {
    const fake = await setup();
    const state = await ok(control(fake, "GET", "/__fake/quirks"));
    expect(state.available).toContainEqual(expect.objectContaining({ name: "revocation_lag", module: "google.sharing", intercepts: false }));
  });

  it("{ms}: a deleted rule keeps granting until the lag passes, though the ACL no longer shows it", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await share(fake, a, BOB, "reader");
    await setQuirks(fake, lag({ ms: 30_000 }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    expect((await call(fake, a, "GET", rulePath("primary", `user:${BOB}`))).status).toBe(404);
    expect((await ok(call(fake, a, "GET", acl("primary")))).items).toHaveLength(1);
    expect((await call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`))).status).toBe(404);
    expect((await ok(call(fake, b, "GET", events(ALICE)))).accessRole).toBe("reader");
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE].busy).toHaveLength(1);
    await advance(fake, 29_999);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
    await advance(fake, 1);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE]).toEqual(notFound);
  });

  it("{calls}: the grantee's next N access checks still see the old role", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "reader");
    await setQuirks(fake, lag({ calls: 2 }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
  });

  it("a downgrade keeps the old role until the lag passes; an upgrade isn't lagged", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const ev = await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await share(fake, a, BOB, "writer");
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    await setQuirks(fake, lag({ ms: 1000 }));
    const changed = await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writerWithoutPrivateAccess" } }));
    expect(changed.role).toBe("writerWithoutPrivateAccess");
    const entry = () => call(fake, b, "GET", entryPath).then((r) => ok(r));
    expect((await entry()).accessRole).toBe("writer");
    await advance(fake, 1000);
    expect((await entry()).accessRole).toBe("writerWithoutPrivateAccess");

    await ok(call(fake, a, "PATCH", rulePath("primary", `user:${BOB}`), { body: { role: "reader" } }));
    expect((await ok(call(fake, b, "PATCH", `${events(ALICE)}/${ev.id}`, { body: { summary: "still mine" } }))).summary).toBe("still mine");
    await advance(fake, 1000);
    expect((await call(fake, b, "PATCH", `${events(ALICE)}/${ev.id}`, { body: { summary: "no" } })).status).toBe(403);

    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "owner" } }));
    expect((await entry()).accessRole).toBe("owner");
  });

  it("a lapsed revocation drops the calendar from the grantee's list, so sharing again doesn't bring it back", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "writer");
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    await setQuirks(fake, lag({ ms: 1000 }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    expect((await call(fake, b, "GET", entryPath)).status).toBe(200);
    await advance(fake, 1000);
    expect((await call(fake, b, "GET", entryPath)).status).toBe(404);
    await setQuirks(fake, {});
    await share(fake, a, BOB, "writer");
    expect((await call(fake, b, "GET", entryPath)).status).toBe(404);
  });

  it("sharing again during the lag is a new rule, not a 409", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "writer");
    await setQuirks(fake, lag({ ms: 60_000 }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    const again = await share(fake, a, BOB, "reader");
    expect(again.role).toBe("reader");
    expect((await ok(call(fake, b, "GET", events(ALICE)))).accessRole).toBe("reader");
    await advance(fake, 60_000);
    expect((await ok(call(fake, b, "GET", events(ALICE)))).accessRole).toBe("reader");
  });

  it("doesn't lag a grant, and is scoped by the account changing the ACL", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const c = await token(fake, CAROL);
    await setQuirks(fake, lag({ ms: 60_000 }, { scope: { accounts: [ALICE] } }));
    await share(fake, a, BOB, "reader");
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
    await share(fake, c, BOB, "reader");
    await ok(call(fake, c, "DELETE", `/calendars/primary/acl/user:${BOB}`), 204);
    expect((await call(fake, b, "GET", events(CAROL))).status).toBe(404);
    await ok(call(fake, a, "DELETE", `/calendars/primary/acl/user:${BOB}`), 204);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
  });

  it("refuses bad params", async () => {
    const fake = await setup();
    for (const params of [undefined, {}, { ms: -1 }, { calls: 0 }, { seconds: 3 }]) {
      const res = await control(fake, "PUT", "/__fake/quirks", lag(params));
      expect(res.status, JSON.stringify(params)).toBe(400);
    }
  });

  it("a lagged revocation survives a snapshot", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "reader");
    await setQuirks(fake, lag({ ms: 5000 }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    const snap = fake.exportSnapshot();
    await advance(fake, 5000);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    fake.importSnapshot(snap);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(200);
  });
});
