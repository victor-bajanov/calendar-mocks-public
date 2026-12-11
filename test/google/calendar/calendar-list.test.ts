import { describe, expect, it } from "vitest";
import { ALICE, BOB, SCOPES, call, googleError, ok, setup, token } from "./helpers.ts";

describe("calendarList", () => {
  it("lists the caller's primary calendar", async () => {
    const fake = await setup({ googleCalendar: { calendars: [{ account: ALICE, timeZone: "Australia/Sydney" }] } });
    const a = await token(fake, ALICE, [SCOPES.calendarList]);
    const body = await ok(call(fake, a, "GET", "/users/me/calendarList", { query: { minAccessRole: "writer", showHidden: "true", maxResults: "250" } }));
    expect(body.kind).toBe("calendar#calendarList");
    expect(body.etag).toMatch(/^".+"$/);
    expect(body).not.toHaveProperty("nextPageToken");
    expect(body.items).toHaveLength(1);
    expect(body.items[0]).toMatchObject({
      kind: "calendar#calendarListEntry",
      id: ALICE,
      summary: ALICE,
      timeZone: "Australia/Sydney",
      accessRole: "owner",
      primary: true,
      selected: true,
    });
  });

  it("applies fields to the list", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const body = await ok(call(fake, a, "GET", "/users/me/calendarList", { query: { fields: "nextPageToken,items(id,accessRole,timeZone,primary)" } }));
    expect(body).toEqual({ items: [{ id: ALICE, accessRole: "owner", timeZone: "UTC", primary: true }] });
  });

  it("gets the primary entry by address or 'primary', and 404s anything else", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const byAddress = await ok(call(fake, a, "GET", `/users/me/calendarList/${encodeURIComponent(ALICE)}`));
    expect(byAddress).toMatchObject({ id: ALICE, primary: true, accessRole: "owner" });
    expect(await ok(call(fake, a, "GET", "/users/me/calendarList/primary"))).toEqual(byAddress);
    const other = await call(fake, a, "GET", `/users/me/calendarList/${encodeURIComponent(BOB)}`, { query: { fields: "id,accessRole,timeZone,primary" } });
    expect(other.status).toBe(404);
    expect(await other.json()).toEqual(googleError(404, "notFound", "Not Found"));
  });

  it("validates minAccessRole and needs a calendar-list scope", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    expect((await call(fake, a, "GET", "/users/me/calendarList", { query: { minAccessRole: "boss" } })).status).toBe(400);
    const ev = await token(fake, ALICE, [SCOPES.events]);
    expect((await call(fake, ev, "GET", "/users/me/calendarList")).status).toBe(403);
  });
});
