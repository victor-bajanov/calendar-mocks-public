/**
 * The request shapes a typical Graph client sends for delegated-access
 * discovery and free/busy, built with plain fetch-style URLs: an address
 * looked up by id-or-UPN then by mail, the target's calendar for canEdit,
 * the caller's calendar list, a permissions read, and getSchedule over an
 * ISO window ending in Z.
 */

import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { createEvent, eventBody, fullToken, grant, graph, makeFake, SEED, TENANT_A } from "./helpers.ts";

const G = "https://graph.microsoft.com/v1.0";

describe("client shapes", () => {
  it("resolves a mailbox address that isn't the UPN through the $filter fallback, then reads its calendar", async () => {
    const fake = await makeFake({
      ...SEED,
      accounts: [...SEED.accounts, { provider: "microsoft", address: "exec@contoso.test", tenant: TENANT_A, displayName: "Exec", attributes: { mail: "boss@contoso.test" } }],
    });
    const alice = await fullToken(fake, "alice@contoso.test");
    const exec = await fullToken(fake, "exec@contoso.test");
    await grant(fake, exec, "alice@contoso.test", "delegateWithoutPrivateEventAccess");

    const direct = await graph(fake, "GET", `${G}/users/${encodeURIComponent("boss@contoso.test")}?$select=id,mail,userPrincipalName`, { token: alice, prefer: null });
    expect(direct.status).toBe(404);
    const u = new URL(`${G}/users`);
    u.searchParams.set("$filter", "mail eq 'boss@contoso.test'");
    u.searchParams.set("$select", "id,mail,userPrincipalName");
    u.searchParams.set("$top", "2");
    const found = await graph(fake, "GET", u.toString(), { token: alice, prefer: null });
    expect(found.status).toBe(200);
    expect(found.body.value).toHaveLength(1);
    const id = found.body.value[0].id;
    const cal = await graph(fake, "GET", `${G}/users/${encodeURIComponent(id)}/calendar?$select=canEdit,owner`, { token: alice, prefer: null });
    expect(cal.status).toBe(200);
    expect(cal.body).toMatchObject({ canEdit: true, owner: { name: "Exec", address: "boss@contoso.test" } });

    const perms = await graph(fake, "GET", `${G}/me/calendar/calendarPermissions`, { token: exec, prefer: null });
    expect(perms.body.value.find((p: any) => p.emailAddress.address === "alice@contoso.test").role).toBe("delegateWithoutPrivateEventAccess");
    const own = await graph(fake, "GET", `${G}/me/calendar?$select=owner`, { token: exec, prefer: null });
    expect(own.body.owner.address).toBe("boss@contoso.test");
  });

  it("answers getSchedule for an ISO window in Z time, in batches of up to 20", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const dave = await fullToken(fake, "dave@contoso.test");
    await createEvent(fake, dave, eventBody("Busy", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const res = await graph(fake, "POST", `${G}/me/calendar/getSchedule`, {
      token: alice,
      prefer: null,
      body: {
        schedules: ["dave@contoso.test", "bob@fabrikam.test"],
        startTime: { dateTime: "2026-01-07T08:00:00.000Z", timeZone: "UTC" },
        endTime: { dateTime: "2026-01-07T11:00:00.000Z", timeZone: "UTC" },
        availabilityViewInterval: 30,
      },
    });
    expect(res.status).toBe(200);
    const [d, b] = res.body.value;
    expect(d).toMatchObject({ scheduleId: "dave@contoso.test", availabilityView: "002200" });
    expect(d.scheduleItems).toEqual([
      { isPrivate: false, status: "busy", start: { dateTime: "2026-01-07T09:00:00.0000000", timeZone: "UTC" }, end: { dateTime: "2026-01-07T10:00:00.0000000", timeZone: "UTC" } },
    ]);
    expect(b.error.responseCode).toBe("ErrorNoFreeBusyAccess");
  });

  it("keeps sharing across snapshot export and import", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const entry = await grant(fake, alice, "dave@contoso.test", "read");
    const snap = fake.exportSnapshot();
    await graph(fake, "DELETE", `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`, { token: alice });
    fake.importSnapshot(snap);
    const dave = await fullToken(fake, "dave@contoso.test");
    expect((await graph(fake, "GET", "/users/alice@contoso.test/calendar", { token: dave })).status).toBe(200);
  });

  it("is exported from the package", () => {
    const p = pkg as Record<string, any>;
    expect(p.graphDirectory).toMatchObject({ name: "graph-directory" });
    expect(typeof p.graphSharing).toBe("function");
    expect(p.GRAPH_CALENDAR_ROLES).toContain("delegateWithPrivateEventAccess");
    expect(p.EXCHANGE_FREEBUSY_STUCK).toBe("exchange_freebusy_stuck");
  });
});
