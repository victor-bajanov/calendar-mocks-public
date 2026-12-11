import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { ALICE, BOB, CAROL, SHARING_SCOPES, acl, call, googleError, ok, rulePath, setup, share, token, type Json } from "./helpers.ts";

const ownerRule = (address: string) => ({
  kind: "calendar#aclRule",
  etag: expect.stringMatching(/^"\d+"$/),
  id: `user:${address}`,
  scope: { type: "user", value: address },
  role: "owner",
});

describe("calendars/{id}/acl", () => {
  it("lists the owner's own rule on a fresh calendar", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const listed = await ok(call(fake, a, "GET", acl("primary")));
    expect(listed).toEqual({ kind: "calendar#acl", etag: expect.stringMatching(/^"\d+"$/), items: [ownerRule(ALICE)] });
    // The calendar's address names the same calendar.
    expect((await ok(call(fake, a, "GET", acl(ALICE)))).items).toEqual([ownerRule(ALICE)]);
    expect(await ok(call(fake, a, "GET", rulePath("primary", `user:${ALICE}`)))).toEqual(ownerRule(ALICE));
  });

  it("inserts, reads, updates, patches and deletes a user rule", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const inserted = await share(fake, a, BOB, "reader");
    expect(inserted).toEqual({
      kind: "calendar#aclRule",
      etag: expect.stringMatching(/^"\d+"$/),
      id: `user:${BOB}`,
      scope: { type: "user", value: BOB },
      role: "reader",
    });
    expect(await ok(call(fake, a, "GET", rulePath("primary", `user:${BOB}`)))).toEqual(inserted);
    // Clients send the rule id unencoded too.
    expect(await ok(call(fake, a, "GET", `${acl("primary")}/user:${BOB}`))).toEqual(inserted);
    expect((await ok(call(fake, a, "GET", acl("primary")))).items.map((r: { id: string }) => r.id)).toEqual([`user:${ALICE}`, `user:${BOB}`]);

    const updated = await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writer", scope: { type: "user", value: BOB } } }));
    expect(updated.role).toBe("writer");
    expect(updated.etag).not.toBe(inserted.etag);
    const patched = await ok(call(fake, a, "PATCH", rulePath("primary", `user:${BOB}`), { body: { role: "freeBusyReader" } }));
    expect(patched).toMatchObject({ id: `user:${BOB}`, role: "freeBusyReader", scope: { type: "user", value: BOB } });
    // An update without a scope keeps the rule's.
    expect((await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writerWithoutPrivateAccess" } }))).role).toBe(
      "writerWithoutPrivateAccess",
    );

    expect((await call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`))).status).toBe(204);
    const gone = await call(fake, a, "GET", rulePath("primary", `user:${BOB}`));
    expect(gone.status).toBe(404);
    expect(await gone.json()).toEqual(googleError(404, "notFound", "Not Found"));
    expect((await call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`))).status).toBe(404);
  });

  it("answers 409 to an insert over an existing rule and keeps its role", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await share(fake, a, BOB, "reader");
    const again = await call(fake, a, "POST", acl("primary"), { body: { role: "writer", scope: { type: "user", value: BOB } } });
    expect(again.status).toBe(409);
    expect(await again.json()).toEqual(googleError(409, "duplicate", "The requested identifier already exists."));
    expect((await ok(call(fake, a, "GET", rulePath("primary", `user:${BOB}`)))).role).toBe("reader");
  });

  it("answers 404 to an update or patch of a rule that doesn't exist", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    for (const method of ["PUT", "PATCH"]) {
      const res = await call(fake, a, method, rulePath("primary", `user:${BOB}`), { body: { role: "writer", scope: { type: "user", value: BOB } } });
      expect(res.status, method).toBe(404);
    }
  });

  it("models default (public) and domain scopes", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const pub = await ok(call(fake, a, "POST", acl("primary"), { body: { role: "freeBusyReader", scope: { type: "default" } } }));
    expect(pub).toMatchObject({ id: "default", scope: { type: "default" }, role: "freeBusyReader" });
    const dom = await ok(call(fake, a, "POST", acl("primary"), { body: { role: "reader", scope: { type: "domain", value: "corp.example.test" } } }));
    expect(dom).toMatchObject({ id: "domain:corp.example.test", scope: { type: "domain", value: "corp.example.test" }, role: "reader" });
    expect((await ok(call(fake, a, "GET", rulePath("primary", "default")))).role).toBe("freeBusyReader");
    expect((await call(fake, a, "DELETE", rulePath("primary", "domain:corp.example.test"))).status).toBe(204);
  });

  it("matches a user rule's address case-insensitively", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const rule = await share(fake, a, "Bob@Example.Test", "reader");
    expect(rule.id).toBe(`user:${BOB}`);
    expect((await ok(call(fake, a, "GET", rulePath("primary", "user:BOB@example.test")))).role).toBe("reader");
  });

  it("refuses an unmodelled scope type with a 501, and bad roles and scopes with a 400", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const group = await call(fake, a, "POST", acl("primary"), { body: { role: "reader", scope: { type: "group", value: "team@example.test" } } });
    expect(group.status).toBe(501);
    expect(await group.json()).toMatchObject({ error: "fake_unimplemented" });
    for (const body of [
      { role: "admin", scope: { type: "user", value: BOB } },
      { scope: { type: "user", value: BOB } },
      { role: "reader" },
      { role: "reader", scope: { type: "user" } },
      { role: "reader", scope: { type: "default", value: "x" } },
      { role: "reader", scope: { type: "planet", value: "x" } },
    ]) {
      const res = await call(fake, a, "POST", acl("primary"), { body });
      expect(res.status, JSON.stringify(body)).toBe(400);
    }
    const scopeChange = await call(fake, a, "PUT", rulePath("primary", `user:${ALICE}`), { body: { role: "reader" } });
    expect(scopeChange.status).toBe(403);
    await share(fake, a, BOB, "reader");
    const moved = await call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "reader", scope: { type: "user", value: CAROL } } });
    expect(moved.status).toBe(400);
    const unknownField = await call(fake, a, "POST", acl("primary"), { body: { role: "reader", scope: { type: "user", value: CAROL }, expires: "x" } });
    expect(unknownField.status).toBe(501);
  });

  it("refuses changes to the owner's own rule", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const err = googleError(403, "cannotChangeOwnAcl", "Cannot change your own access level.");
    for (const [method, path, body] of [
      ["POST", acl("primary"), { role: "reader", scope: { type: "user", value: ALICE } }],
      ["PUT", rulePath("primary", `user:${ALICE}`), { role: "reader" }],
      ["PATCH", rulePath("primary", `user:${ALICE}`), { role: "reader" }],
      ["DELETE", rulePath("primary", `user:${ALICE}`), undefined],
    ] as const) {
      const res = await call(fake, a, method, path, body === undefined ? {} : { body });
      expect(res.status, method).toBe(403);
      expect(await res.json()).toEqual(err);
    }
  });

  it("takes sendNotifications as a boolean", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const quiet = await call(fake, a, "POST", acl("primary"), { body: { role: "reader", scope: { type: "user", value: BOB } }, query: { sendNotifications: "false" } });
    expect(quiet.status).toBe(200);
    const bad = await call(fake, a, "PATCH", rulePath("primary", `user:${BOB}`), { body: { role: "writer" }, query: { sendNotifications: "maybe" } });
    expect(bad.status).toBe(400);
    expect(((await bad.json()) as Json).error.errors[0]).toMatchObject({ reason: "invalidParameter", location: "sendNotifications" });
  });

  it("applies fields and pages the list", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await share(fake, a, BOB, "reader");
    await share(fake, a, CAROL, "writer");
    const page1 = await ok(call(fake, a, "GET", acl("primary"), { query: { maxResults: "2" } }));
    expect(page1.items).toHaveLength(2);
    expect(typeof page1.nextPageToken).toBe("string");
    const page2 = await ok(call(fake, a, "GET", acl("primary"), { query: { maxResults: "2", pageToken: page1.nextPageToken } }));
    expect(page2.items.map((r: { id: string }) => r.id)).toEqual([`user:${CAROL}`]);
    expect(page2.nextPageToken).toBeUndefined();
    const slim = await ok(call(fake, a, "GET", acl("primary"), { query: { fields: "items(id,role)" } }));
    expect(slim).toEqual({
      items: [
        { id: `user:${ALICE}`, role: "owner" },
        { id: `user:${BOB}`, role: "reader" },
        { id: `user:${CAROL}`, role: "writer" },
      ],
    });
    expect((await call(fake, a, "GET", acl("primary"), { query: { pageToken: "garbage" } })).status).toBe(400);
  });

  it("needs owner access: notFound without access, requiredAccessLevel below owner", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const c = await token(fake, CAROL);
    expect((await call(fake, b, "GET", acl(ALICE))).status).toBe(404);
    await share(fake, a, BOB, "writer");
    const writer = await call(fake, b, "GET", acl(ALICE));
    expect(writer.status).toBe(403);
    expect(await writer.json()).toEqual(googleError(403, "requiredAccessLevel", "You need to have owner access to this calendar.", "calendar"));
    // An owner rule lets the grantee manage sharing.
    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "owner" } }));
    await share(fake, b, CAROL, "reader", ALICE);
    expect((await ok(call(fake, c, "GET", `/calendars/${encodeURIComponent(ALICE)}/events`))).accessRole).toBe("reader");
  });

  it("needs calendar.acls to write and calendar.acls.readonly (or more) to read", async () => {
    const fake = await setup();
    const ro = await token(fake, ALICE, [SHARING_SCOPES.aclsReadonly]);
    expect((await call(fake, ro, "GET", acl("primary"))).status).toBe(200);
    const write = await call(fake, ro, "POST", acl("primary"), { body: { role: "reader", scope: { type: "user", value: BOB } } });
    expect(write.status).toBe(403);
    expect(((await write.json()) as Json).error.errors[0].reason).toBe("insufficientPermissions");
    const rw = await token(fake, ALICE, [SHARING_SCOPES.acls]);
    await share(fake, rw, BOB, "reader");
    const events = await token(fake, ALICE, [SHARING_SCOPES.events]);
    expect((await call(fake, events, "GET", acl("primary"))).status).toBe(403);
  });

  it("is exported from the package entry point", () => {
    expect(pkg.googleSharing.name).toBe("google.sharing");
    expect([pkg.GOOGLE_SHARING_PROPAGATION_QUIRK, pkg.GOOGLE_SHARING_REVOCATION_QUIRK]).toEqual(["sharing_propagation_delay", "revocation_lag"]);
  });
});
