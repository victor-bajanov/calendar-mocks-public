import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, SHARING_SCOPES, call, googleError, ok, rulePath, setup, share, token, type Json } from "./helpers.ts";
import { listEntry } from "./helpers.ts";

const ids = (body: Json): string[] => body.items.map((e: { id: string }) => e.id);

describe("users/me/calendarList with shared calendars", () => {
  it("sharing alone doesn't add the calendar to the grantee's list; calendarList.insert does", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "writer");
    expect(ids(await ok(call(fake, b, "GET", "/users/me/calendarList")))).toEqual([BOB]);
    expect((await call(fake, b, "GET", listEntry(ALICE))).status).toBe(404);

    const inserted = await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    expect(inserted).toMatchObject({ kind: "calendar#calendarListEntry", id: ALICE, accessRole: "writer", timeZone: "UTC" });
    expect(inserted.primary).toBeUndefined();
    // The insert answers what a get then reads.
    expect(await ok(call(fake, b, "GET", listEntry(ALICE)))).toEqual(inserted);
    expect(ids(await ok(call(fake, b, "GET", "/users/me/calendarList")))).toEqual([BOB, ALICE]);
  });

  it("calendarList.insert is idempotent, and notFound without access", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const none = await call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } });
    expect(none.status).toBe(404);
    expect(await none.json()).toEqual(googleError(404, "notFound", "Not Found"));
    expect((await call(fake, b, "POST", "/users/me/calendarList", { body: { id: "nobody@example.test" } })).status).toBe(404);
    await share(fake, a, BOB, "reader");
    const first = await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    const again = await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    expect(again).toEqual(first);
    expect(ids(await ok(call(fake, b, "GET", "/users/me/calendarList")))).toEqual([BOB, ALICE]);
    // The caller's own primary is always listed.
    expect((await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: "primary" } }))).primary).toBe(true);
  });

  it("a freeBusyReader can list the calendar too", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "freeBusyReader");
    expect((await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }))).accessRole).toBe("freeBusyReader");
  });

  it("calendarList.delete removes an entry; the primary stays", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "writer");
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    expect((await call(fake, b, "DELETE", listEntry(ALICE))).status).toBe(204);
    expect((await call(fake, b, "GET", listEntry(ALICE))).status).toBe(404);
    expect((await call(fake, b, "DELETE", listEntry(ALICE))).status).toBe(404);
    // Removing it from the list doesn't touch the sharing.
    expect((await ok(call(fake, b, "GET", `/calendars/${encodeURIComponent(ALICE)}/events`))).accessRole).toBe("writer");
    const primary = await call(fake, b, "DELETE", listEntry("primary"));
    expect(primary.status).toBe(403);
    expect((await call(fake, b, "DELETE", listEntry(BOB))).status).toBe(403);
    expect(ids(await ok(call(fake, b, "GET", "/users/me/calendarList")))).toEqual([BOB]);
  });

  it("revoking the share removes the entry, and a new share doesn't bring it back", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "writer");
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    expect((await call(fake, b, "GET", listEntry(ALICE))).status).toBe(404);
    await share(fake, a, BOB, "writer");
    expect((await call(fake, b, "GET", listEntry(ALICE))).status).toBe(404);
  });

  it("the entry's accessRole follows the rule, writerWithoutPrivateAccess included", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const c = await token(fake, CAROL);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "writer");
    await share(fake, c, BOB, "reader");
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    await ok(call(fake, b, "POST", "/users/me/calendarList", { body: { id: CAROL } }));
    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writerWithoutPrivateAccess" } }));
    expect((await ok(call(fake, b, "GET", listEntry(ALICE), { query: { fields: "id,accessRole,timeZone,primary" } })))).toEqual({
      id: ALICE,
      accessRole: "writerWithoutPrivateAccess",
      timeZone: "UTC",
    });
    const writable = await ok(
      call(fake, b, "GET", "/users/me/calendarList", {
        query: { minAccessRole: "writer", showHidden: "true", maxResults: "250", fields: "nextPageToken,items(id,accessRole,timeZone,primary)" },
      }),
    );
    expect(writable).toEqual({
      items: [
        { id: BOB, accessRole: "owner", timeZone: "UTC", primary: true },
        { id: ALICE, accessRole: "writerWithoutPrivateAccess", timeZone: "UTC" },
      ],
    });
    const all = await ok(call(fake, b, "GET", "/users/me/calendarList"));
    expect(all.items.map((e: { id: string; accessRole: string }) => [e.id, e.accessRole])).toEqual([
      [BOB, "owner"],
      [ALICE, "writerWithoutPrivateAccess"],
      [CAROL, "reader"],
    ]);
  });

  it("needs a calendar-list scope to insert or delete", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await share(fake, a, BOB, "writer");
    const ro = await token(fake, BOB, [SHARING_SCOPES.calendarListReadonly]);
    const res = await call(fake, ro, "POST", "/users/me/calendarList", { body: { id: ALICE } });
    expect(res.status).toBe(403);
    expect(((await res.json()) as Json).error.errors[0].reason).toBe("insufficientPermissions");
    const rw = await token(fake, BOB, [SHARING_SCOPES.calendarList]);
    await ok(call(fake, rw, "POST", "/users/me/calendarList", { body: { id: ALICE } }));
    expect((await call(fake, ro, "DELETE", listEntry(ALICE))).status).toBe(403);
    expect((await call(fake, rw, "DELETE", listEntry(ALICE))).status).toBe(204);
  });

  it("refuses an unmodelled insert field with a 501 and a missing id with a 400", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "reader");
    expect((await call(fake, b, "POST", "/users/me/calendarList", { body: { id: ALICE, summaryOverride: "A" } })).status).toBe(501);
    expect((await call(fake, b, "POST", "/users/me/calendarList", { body: {} })).status).toBe(400);
  });
});
