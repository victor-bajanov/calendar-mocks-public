import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, DAVE, acl, call, events, freeBusy, insert, ok, rulePath, setup, share, timed, token } from "./helpers.ts";

const busyNine = { busy: [{ start: "2026-01-07T09:00:00Z", end: "2026-01-07T10:00:00Z" }] };
const notFound = { errors: [{ domain: "global", reason: "notFound" }], busy: [] };

describe("what an ACL rule gives the grantee", () => {
  it("nothing without a rule: events notFound, free/busy a notFound error per calendar", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    const fb = await freeBusy(fake, b, [ALICE, "stranger@example.test", BOB]);
    expect(fb.calendars).toEqual({ [ALICE]: notFound, "stranger@example.test": notFound, [BOB]: { busy: [] } });
  });

  it("freeBusyReader: free/busy, but no events", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await share(fake, a, BOB, "freeBusyReader");
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE]).toEqual(busyNine);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
  });

  it("reader: events read-only; writer: writes; deleting the rule takes it all away", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const ev = await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await share(fake, a, BOB, "reader");
    const listed = await ok(call(fake, b, "GET", events(ALICE)));
    expect(listed.accessRole).toBe("reader");
    expect(listed.items.map((e: { summary: string }) => e.summary)).toEqual(["alice's"]);
    expect((await call(fake, b, "PATCH", `${events(ALICE)}/${ev.id}`, { body: { summary: "bob's" } })).status).toBe(403);

    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writer" } }));
    expect((await ok(call(fake, b, "PATCH", `${events(ALICE)}/${ev.id}`, { body: { summary: "edited" } }))).summary).toBe("edited");
    const made = await insert(fake, b, timed("by bob", "2026-01-07T11:00:00Z", "2026-01-07T12:00:00Z"), ALICE);
    expect(made.creator).toEqual({ email: BOB });
    expect(made.organizer).toEqual({ email: ALICE, self: true });
    expect((await ok(call(fake, b, "GET", events(ALICE)))).accessRole).toBe("writer");

    await ok(call(fake, a, "DELETE", rulePath("primary", `user:${BOB}`)), 204);
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE]).toEqual(notFound);
  });

  it("a role of none grants nothing", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "none");
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE]).toEqual(notFound);
  });

  it("a domain rule reaches every account at that domain, a default rule everyone", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const c = await token(fake, CAROL);
    const d = await token(fake, DAVE);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await ok(call(fake, a, "POST", acl("primary"), { body: { role: "reader", scope: { type: "domain", value: "corp.example.test" } } }));
    expect((await ok(call(fake, c, "GET", events(ALICE)))).accessRole).toBe("reader");
    expect((await ok(call(fake, d, "GET", events(ALICE)))).accessRole).toBe("reader");
    expect((await call(fake, b, "GET", events(ALICE))).status).toBe(404);
    await ok(call(fake, a, "POST", acl("primary"), { body: { role: "freeBusyReader", scope: { type: "default" } } }));
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE]).toEqual(busyNine);
    // The best of several matching rules wins.
    await share(fake, a, CAROL, "writer");
    expect((await ok(call(fake, c, "GET", events(ALICE)))).accessRole).toBe("writer");
    expect((await ok(call(fake, d, "GET", events(ALICE)))).accessRole).toBe("reader");
  });

  it("free/busy across several accounts answers each calendar on its own", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const c = await token(fake, CAROL);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await insert(fake, c, timed("carol's", "2026-01-07T13:00:00Z", "2026-01-07T14:00:00Z"));
    await share(fake, a, BOB, "freeBusyReader");
    const fb = await freeBusy(fake, b, [ALICE, CAROL, "primary"]);
    expect(fb.calendars).toEqual({ [ALICE]: busyNine, [CAROL]: notFound, primary: { busy: [] } });
  });

  it("a rule for an address with no account yet applies once the account exists", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    await insert(fake, a, timed("alice's", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    await share(fake, a, "erin@example.test", "freeBusyReader");
    fake.store.directory.addAccount({ provider: "google", address: "erin@example.test" });
    const e = await token(fake, "erin@example.test");
    expect((await freeBusy(fake, e, [ALICE])).calendars[ALICE]).toEqual(busyNine);
  });
});
