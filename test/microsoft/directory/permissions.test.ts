import { describe, expect, it } from "vitest";
import { createEvent, eventBody, fullToken, grant, graph, graphErrorCode, makeFake, permissions, SCOPE_READ, setOrgDefault, tokenFor } from "./helpers.ts";

const ORG_ROLES = ["none", "freeBusyRead", "limitedRead", "read"];
const ALL_ROLES = [...ORG_ROLES, "write", "delegateWithoutPrivateEventAccess", "delegateWithPrivateEventAccess"];
const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";

describe("calendarPermissions", () => {
  it("lists a work mailbox's My Organization and Anonymous entries by default", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const res = await graph(fake, "GET", "/me/calendar/calendarPermissions", { token: alice });
    expect(res.status).toBe(200);
    expect(res.body["@odata.context"]).toMatch(/\$metadata#users\('.+'\)\/calendar\/calendarPermissions$/);
    expect(res.body.value).toEqual([
      { id: "RGVmYXVsdA==", isRemovable: false, isInsideOrganization: true, role: "freeBusyRead", allowedRoles: ORG_ROLES, emailAddress: { name: "My Organization" } },
      { id: "QW5vbnltb3Vz", isRemovable: false, isInsideOrganization: false, role: "none", allowedRoles: ORG_ROLES, emailAddress: { name: "Anonymous" } },
    ]);
  });

  it("lists nothing for a personal mailbox, which has no organisation", async () => {
    const fake = await makeFake();
    const carol = await fullToken(fake, "carol@outlook.test");
    expect(await permissions(fake, carol)).toEqual([]);
  });

  it("creates, gets, patches and deletes a user's entry", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const created = await grant(fake, alice, "Dave@contoso.test", "write");
    expect(created).toMatchObject({
      isRemovable: true,
      isInsideOrganization: true,
      role: "write",
      allowedRoles: ALL_ROLES,
      emailAddress: { name: "Dave Example", address: "dave@contoso.test" },
    });
    expect(created.id).toBe(btoa("ExchangePublishedUser.dave@contoso.test"));
    const url = `/me/calendar/calendarPermissions/${encodeURIComponent(created.id)}`;
    const got = await graph(fake, "GET", url, { token: alice });
    expect(got.status).toBe(200);
    expect(got.body).toMatchObject({ id: created.id, role: "write" });

    const patched = await graph(fake, "PATCH", url, { token: alice, body: { role: "delegateWithPrivateEventAccess" } });
    expect(patched.status).toBe(200);
    expect(patched.body.role).toBe("delegateWithPrivateEventAccess");
    expect((await permissions(fake, alice)).map((p) => p.role)).toEqual(["freeBusyRead", "none", "delegateWithPrivateEventAccess"]);

    expect((await graph(fake, "DELETE", url, { token: alice })).status).toBe(204);
    const gone = await graph(fake, "GET", url, { token: alice });
    expect(gone.status).toBe(404);
    expect(graphErrorCode(gone)).toBe("ErrorItemNotFound");
    expect((await graph(fake, "DELETE", url, { token: alice })).status).toBe(404);
  });

  it("offers an address outside the organisation the non-delegate roles only", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const ext = await grant(fake, alice, "bob@fabrikam.test", "read");
    expect(ext).toMatchObject({ isInsideOrganization: false, isRemovable: true, allowedRoles: ORG_ROLES });
    const refused = await graph(fake, "POST", "/me/calendar/calendarPermissions", {
      token: alice,
      body: { emailAddress: { address: "gina@example.com" }, role: "delegateWithoutPrivateEventAccess" },
    });
    expect(refused.status).toBe(400);
    expect(graphErrorCode(refused)).toBe("ErrorInvalidParameter");
  });

  it("refuses bad writes: a duplicate, a missing address, an unknown or disallowed role, the fixed entries", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    await grant(fake, alice, "dave@contoso.test", "read");
    const post = (body: unknown) => graph(fake, "POST", "/me/calendar/calendarPermissions", { token: alice, body });
    for (const body of [
      { emailAddress: { address: "DAVE@contoso.test" }, role: "read" },
      { emailAddress: { name: "x" }, role: "read" },
      { emailAddress: { address: "x@contoso.test" }, role: "owner" },
      { emailAddress: { address: "x@contoso.test" } },
      { emailAddress: { address: "alice@contoso.test" }, role: "read" },
    ]) {
      const res = await post(body);
      expect(res.status, JSON.stringify(body)).toBe(400);
      expect(graphErrorCode(res)).toBe("ErrorInvalidParameter");
    }
    const org = "/me/calendar/calendarPermissions/RGVmYXVsdA%3D%3D";
    const write = await graph(fake, "PATCH", org, { token: alice, body: { role: "write" } });
    expect(write.status).toBe(400);
    const del = await graph(fake, "DELETE", org, { token: alice });
    expect(del.status).toBe(400);
    const other = await graph(fake, "PATCH", org, { token: alice, body: { isRemovable: true } });
    expect(other.status).toBe(400);
  });

  it("needs Calendars.ReadWrite to write and Calendars.Read to list", async () => {
    const fake = await makeFake();
    const ro = await tokenFor(fake, "dave@contoso.test", SCOPE_READ);
    expect((await graph(fake, "GET", "/me/calendar/calendarPermissions", { token: ro })).status).toBe(200);
    const res = await graph(fake, "POST", "/me/calendar/calendarPermissions", { token: ro, body: { emailAddress: { address: "alice@contoso.test" }, role: "read" } });
    expect(res.status).toBe(403);
    expect(graphErrorCode(res)).toBe("ErrorAccessDenied");
  });

  it("lets only the owner manage a calendar's permissions", async () => {
    const fake = await makeFake();
    const dave = await fullToken(fake, "dave@contoso.test");
    const alice = await fullToken(fake, "alice@contoso.test");
    await grant(fake, dave, "alice@contoso.test", "delegateWithPrivateEventAccess");
    const res = await graph(fake, "GET", "/users/dave@contoso.test/calendar/calendarPermissions", { token: alice });
    expect(res.status).toBe(403);
    const own = await graph(fake, "GET", "/users/alice@contoso.test/calendar/calendarPermissions", { token: alice });
    expect(own.status).toBe(200);
  });
});

describe("roles drive access to another mailbox's events", () => {
  async function setup() {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const dave = await fullToken(fake, "dave@contoso.test");
    const ev = await createEvent(fake, alice, eventBody("Alice's", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const read = async () => (await graph(fake, "GET", `/users/alice@contoso.test/calendarView?${WINDOW}`, { token: dave })).status;
    const write = async () =>
      (await graph(fake, "PATCH", `/users/alice@contoso.test/events/${encodeURIComponent(ev.id)}`, { token: dave, body: { subject: "x" } })).status;
    return { fake, alice, dave, read, write };
  }

  it("gives nothing beyond free/busy by default", async () => {
    const { read, write } = await setup();
    expect(await read()).toBe(403);
    expect(await write()).toBe(403);
  });

  it("reads from read up (not limitedRead), writes with write and the delegate roles", async () => {
    const { fake, alice, read, write } = await setup();
    const entry = await grant(fake, alice, "dave@contoso.test", "limitedRead");
    expect(await read()).toBe(403);
    const url = `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`;
    const cases: [string, number, number][] = [
      ["read", 200, 403],
      ["write", 200, 200],
      ["delegateWithoutPrivateEventAccess", 200, 200],
      ["delegateWithPrivateEventAccess", 200, 200],
      ["none", 403, 403],
    ];
    for (const [role, r, w] of cases) {
      expect((await graph(fake, "PATCH", url, { token: alice, body: { role } })).status).toBe(200);
      expect(await read(), role).toBe(r);
      expect(await write(), role).toBe(w);
    }
  });

  it("applies My Organization to the tenant, and a user's own entry over it", async () => {
    const { fake, alice, read } = await setup();
    await setOrgDefault(fake, alice, "read");
    expect(await read()).toBe(200);
    await grant(fake, alice, "dave@contoso.test", "none");
    expect(await read()).toBe(403);
  });
});
