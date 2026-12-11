import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, DAVE, acl, call, control, events, ok, setup, token } from "./helpers.ts";

describe("seed section googleSharing", () => {
  it("seeds ACL rules and calendar-list entries", async () => {
    const fake = await setup({
      googleSharing: {
        acl: [
          { calendar: ALICE, scope: { type: "user", value: BOB }, role: "writer" },
          { calendar: ALICE, scope: { type: "domain", value: "corp.example.test" }, role: "freeBusyReader" },
        ],
        calendarList: [{ account: BOB, calendar: ALICE }],
      },
    });
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const c = await token(fake, CAROL);
    expect((await ok(call(fake, a, "GET", acl("primary")))).items.map((r: { id: string; role: string }) => [r.id, r.role])).toEqual([
      [`user:${ALICE}`, "owner"],
      [`user:${BOB}`, "writer"],
      ["domain:corp.example.test", "freeBusyReader"],
    ]);
    expect((await ok(call(fake, b, "GET", `/users/me/calendarList/${encodeURIComponent(ALICE)}`))).accessRole).toBe("writer");
    expect((await ok(call(fake, b, "GET", events(ALICE)))).accessRole).toBe("writer");
    const fb = await ok(
      call(fake, c, "POST", "/freeBusy", { body: { timeMin: "2026-01-07T00:00:00Z", timeMax: "2026-01-08T00:00:00Z", items: [{ id: ALICE }] } }),
    );
    expect(fb.calendars[ALICE]).toEqual({ busy: [] });
  });

  it("refuses a bad seed as a whole", async () => {
    const fake = await setup();
    for (const body of [
      { acl: [{ calendar: "nobody@example.test", scope: { type: "user", value: BOB }, role: "reader" }] },
      { acl: [{ calendar: ALICE, scope: { type: "user", value: BOB }, role: "boss" }] },
      { acl: [{ calendar: ALICE, scope: { type: "user", value: ALICE }, role: "reader" }] },
      { acl: [{ calendar: ALICE, scope: { type: "user", value: BOB }, role: "reader", extra: 1 }] },
      { calendarList: [{ account: BOB, calendar: ALICE }] },
      { wat: [] },
      [],
    ]) {
      const res = await control(fake, "POST", "/__fake/seed", { googleSharing: body });
      expect(res.status, JSON.stringify(body)).toBe(400);
    }
    const a = await token(fake, ALICE);
    expect((await ok(call(fake, a, "GET", acl("primary")))).items).toHaveLength(1);
  });

  it("is in the state dump and cleared by reset", async () => {
    const fake = await setup({ googleSharing: { acl: [{ calendar: ALICE, scope: { type: "user", value: DAVE }, role: "reader" }] } });
    const state = await ok(control(fake, "GET", "/__fake/state"));
    expect(JSON.stringify(state)).toContain("google.sharing");
    await ok(control(fake, "POST", "/__fake/reset", {}));
    expect(fake.store.dump().slots["google.sharing.state"]).toEqual({ rules: {}, rev: 0 });
  });
});
