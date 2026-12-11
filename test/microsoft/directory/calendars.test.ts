import { describe, expect, it } from "vitest";
import { control, fullToken, grant, graph, graphErrorCode, makeFake, SEED } from "./helpers.ts";

describe("GET …/calendar", () => {
  it("describes the caller's own default calendar", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const res = await graph(fake, "GET", "/me/calendar", { token: alice });
    expect(res.status).toBe(200);
    expect(res.body).toMatchObject({
      name: "Calendar",
      isDefaultCalendar: true,
      canEdit: true,
      canShare: true,
      canViewPrivateItems: true,
      isRemovable: false,
      owner: { name: "Alice Example", address: "alice@contoso.test" },
    });
    expect(typeof res.body.id).toBe("string");
    const sel = await graph(fake, "GET", "/me/calendar?$select=owner", { token: alice });
    expect(Object.keys(sel.body).sort()).toEqual(["@odata.context", "id", "owner"]);
    expect((await graph(fake, "GET", "/me/calendar?$select=nope", { token: alice })).status).toBe(400);
  });

  it("follows the caller's role on another mailbox's calendar", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const dave = await fullToken(fake, "dave@contoso.test");
    const path = "/users/dave@contoso.test/calendar?$select=canEdit,owner,canViewPrivateItems";
    const denied = await graph(fake, "GET", path, { token: alice });
    expect(denied.status).toBe(403);
    expect(graphErrorCode(denied)).toBe("ErrorAccessDenied");
    const entry = await grant(fake, dave, "alice@contoso.test", "read");
    const patch = (role: string) => graph(fake, "PATCH", `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`, { token: dave, body: { role } });
    const cases: [string, boolean, boolean][] = [
      ["read", false, false],
      ["write", true, false],
      ["delegateWithoutPrivateEventAccess", true, false],
      ["delegateWithPrivateEventAccess", true, true],
    ];
    for (const [role, canEdit, canViewPrivateItems] of cases) {
      await patch(role);
      const res = await graph(fake, "GET", path, { token: alice });
      expect(res.status, role).toBe(200);
      expect(res.body, role).toMatchObject({ canEdit, canViewPrivateItems, owner: { address: "dave@contoso.test" } });
    }
    const unknown = await graph(fake, "GET", "/users/nobody@contoso.test/calendar", { token: alice });
    expect(unknown.status).toBe(404);
    expect(graphErrorCode(unknown)).toBe("ErrorInvalidUser");
  });
});

describe("GET /me/calendars", () => {
  it("lists the default calendar, plus calendars the caller added, whose canEdit outlives the share", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const dave = await fullToken(fake, "dave@contoso.test");
    const url = "/me/calendars?$select=name,canEdit,owner,isDefaultCalendar&$top=100";
    let res = await graph(fake, "GET", url, { token: alice });
    expect(res.status).toBe(200);
    expect(res.body.value).toEqual([
      expect.objectContaining({ name: "Calendar", isDefaultCalendar: true, canEdit: true, owner: { name: "Alice Example", address: "alice@contoso.test" } }),
    ]);

    const entry = await grant(fake, dave, "alice@contoso.test", "write");
    // Not listed until the recipient adds (accepts) it.
    expect((await graph(fake, "GET", url, { token: alice })).body.value).toHaveLength(1);
    expect((await control(fake, "POST", "/seed", { graphDirectory: { sharedCalendars: [{ mailbox: "alice@contoso.test", owner: "dave@contoso.test" }] } })).status).toBe(200);
    res = await graph(fake, "GET", url, { token: alice });
    expect(res.body.value).toHaveLength(2);
    expect(res.body.value[1]).toMatchObject({ name: "Dave Example", isDefaultCalendar: false, canEdit: true, owner: { name: "Dave Example", address: "dave@contoso.test" } });

    await graph(fake, "DELETE", `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`, { token: dave });
    res = await graph(fake, "GET", url, { token: alice });
    expect(res.body.value[1].canEdit).toBe(true);
    expect((await graph(fake, "GET", "/users/dave@contoso.test/calendar", { token: alice })).status).toBe(403);

    const paged = await graph(fake, "GET", "/me/calendars?$top=1", { token: alice });
    expect(paged.body.value).toHaveLength(1);
    const next = await graph(fake, "GET", paged.body["@odata.nextLink"], { token: alice });
    expect(next.body.value[0].owner.address).toBe("dave@contoso.test");
  });
});

describe("seed section graphDirectory", () => {
  it("seeds user entries and default roles, and rejects a bad seed whole", async () => {
    const fake = await makeFake({
      ...SEED,
      graphDirectory: {
        permissions: [{ mailbox: "dave@contoso.test", address: "alice@contoso.test", role: "delegateWithPrivateEventAccess" }],
        defaults: [{ mailbox: "dave@contoso.test", organization: "none" }],
      },
    });
    const dave = await fullToken(fake, "dave@contoso.test");
    const perms = (await graph(fake, "GET", "/me/calendar/calendarPermissions", { token: dave })).body.value;
    expect(perms.map((p: any) => [p.emailAddress.name, p.role])).toEqual([
      ["My Organization", "none"],
      ["Anonymous", "none"],
      ["Alice Example", "delegateWithPrivateEventAccess"],
    ]);
    for (const bad of [
      { permissions: [{ mailbox: "nobody@contoso.test", address: "alice@contoso.test", role: "read" }] },
      { permissions: [{ mailbox: "dave@contoso.test", address: "alice@contoso.test", role: "owner" }] },
      { defaults: [{ mailbox: "dave@contoso.test", organization: "write" }] },
      { sharedCalendars: [{ mailbox: "dave@contoso.test", owner: "gina@example.com" }] },
      { nope: [] },
    ]) {
      const res = await control(fake, "POST", "/seed", { graphDirectory: bad });
      expect(res.status, JSON.stringify(bad)).not.toBe(200);
    }
    expect((await graph(fake, "GET", "/me/calendar/calendarPermissions", { token: dave })).body.value).toHaveLength(3);
  });
});
