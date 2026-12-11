import { describe, expect, it } from "vitest";
import { ALICE, BOB, call, events, freeBusy, googleError, insert, ok, rulePath, setup, share, timed, token, type Json } from "./helpers.ts";

/** What a viewer without private access loses of someone else's private event. */
const HIDDEN = ["summary", "description", "location", "attendees", "extendedProperties", "colorId", "conferenceData", "hangoutLink", "creator", "organizer"];

async function aliceWithPrivate(role: string) {
  const fake = await setup();
  const a = await token(fake, ALICE);
  const b = await token(fake, BOB);
  const secret = await insert(
    fake,
    a,
    timed("doctor", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", {
      visibility: "private",
      description: "results",
      location: "clinic",
      colorId: "3",
      attendees: [{ email: "gp@example.test" }],
      extendedProperties: { private: { k: "v" } },
    }),
  );
  const plain = await insert(fake, a, timed("standup", "2026-01-07T11:00:00Z", "2026-01-07T11:15:00Z"));
  await share(fake, a, BOB, role);
  return { fake, a, b, secret, plain };
}

const byId = (list: Json, id: string): Json => list.items.find((e: Json) => e.id === id);

describe("private events and delegated access", () => {
  for (const role of ["writer", "owner"]) {
    it(`${role}: sees a private event's details`, async () => {
      const { fake, b, secret } = await aliceWithPrivate(role);
      const got = await ok(call(fake, b, "GET", `${events(ALICE)}/${secret.id}`));
      expect(got).toMatchObject({ summary: "doctor", description: "results", visibility: "private" });
      expect(byId(await ok(call(fake, b, "GET", events(ALICE))), secret.id).summary).toBe("doctor");
    });
  }

  for (const role of ["reader", "writerWithoutPrivateAccess"]) {
    it(`${role}: sees a private event as busy time only`, async () => {
      const { fake, b, secret, plain } = await aliceWithPrivate(role);
      const listed = await ok(call(fake, b, "GET", events(ALICE)));
      expect(listed.accessRole).toBe(role);
      const hidden = byId(listed, secret.id);
      for (const key of HIDDEN) expect(hidden, key).not.toHaveProperty(key);
      expect(hidden).toMatchObject({
        kind: "calendar#event",
        id: secret.id,
        status: "confirmed",
        start: { dateTime: "2026-01-07T09:00:00Z" },
        end: { dateTime: "2026-01-07T10:00:00Z" },
        iCalUID: secret.iCalUID,
        // Real Google keeps `visibility` on the redacted event: it is how a
        // client knows to show it as "Busy" rather than an untitled event. A
        // live delegated-access run against Google (November 2026, a
        // writerWithoutPrivateAccess viewer) rendered the event "Busy", which
        // the client derives from `visibility` alone (a missing summary reads
        // as an empty title).
        visibility: "private",
      });
      // Other events keep their details.
      expect(byId(listed, plain.id).summary).toBe("standup");
      const got = await ok(call(fake, b, "GET", `${events(ALICE)}/${secret.id}`));
      expect(got).toEqual(hidden);
      // The owner still sees everything.
      const own = await ok(call(fake, await token(fake, ALICE), "GET", `/calendars/primary/events/${secret.id}`));
      expect(own.summary).toBe("doctor");
    });
  }

  it("fields still apply to a hidden event", async () => {
    const { fake, b, secret } = await aliceWithPrivate("reader");
    const slim = await ok(call(fake, b, "GET", events(ALICE), { query: { fields: "accessRole,items(id,summary,start)" } }));
    expect(slim).toEqual({
      accessRole: "reader",
      items: [
        { id: secret.id, start: { dateTime: "2026-01-07T09:00:00Z" } },
        expect.objectContaining({ summary: "standup" }),
      ],
    });
  });

  it("confidential counts as private", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { visibility: "confidential" }));
    await share(fake, a, BOB, "reader");
    const got = await ok(call(fake, b, "GET", `${events(ALICE)}/${ev.id}`));
    expect(got).not.toHaveProperty("summary");
    expect(got.visibility).toBe("confidential");
  });

  it("the event's creator sees their own private event on someone else's calendar", async () => {
    const { fake, a, b } = await aliceWithPrivate("writer");
    const mine = await insert(fake, b, timed("bob's private", "2026-01-07T13:00:00Z", "2026-01-07T14:00:00Z", { visibility: "private" }), ALICE);
    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writerWithoutPrivateAccess" } }));
    expect((await ok(call(fake, b, "GET", `${events(ALICE)}/${mine.id}`))).summary).toBe("bob's private");
  });

  it("writerWithoutPrivateAccess can't change a private event it didn't create, but can change the rest", async () => {
    const { fake, b, secret, plain } = await aliceWithPrivate("writerWithoutPrivateAccess");
    const err = googleError(403, "requiredAccessLevel", "You need to have writer access to this calendar.", "calendar");
    for (const [method, body] of [
      ["PATCH", { summary: "x" }],
      ["PUT", timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z")],
      ["DELETE", undefined],
    ] as const) {
      const res = await call(fake, b, method, `${events(ALICE)}/${secret.id}`, body === undefined ? {} : { body });
      expect(res.status, method).toBe(403);
      expect(await res.json()).toEqual(err);
    }
    expect((await ok(call(fake, b, "PATCH", `${events(ALICE)}/${plain.id}`, { body: { summary: "moved" } }))).summary).toBe("moved");
    const mine = await insert(fake, b, timed("bob's", "2026-01-07T15:00:00Z", "2026-01-07T16:00:00Z", { visibility: "private" }), ALICE);
    expect((await call(fake, b, "DELETE", `${events(ALICE)}/${mine.id}`)).status).toBe(204);
  });

  it("private events stay busy in free/busy", async () => {
    const { fake, b } = await aliceWithPrivate("freeBusyReader");
    expect((await freeBusy(fake, b, [ALICE])).calendars[ALICE].busy).toEqual([
      { start: "2026-01-07T09:00:00Z", end: "2026-01-07T10:00:00Z" },
      { start: "2026-01-07T11:00:00Z", end: "2026-01-07T11:15:00Z" },
    ]);
  });

  it("incremental sync hides the same way", async () => {
    const { fake, a, b, secret } = await aliceWithPrivate("reader");
    const full = await ok(call(fake, b, "GET", events(ALICE)));
    await ok(call(fake, a, "PATCH", `/calendars/primary/events/${secret.id}`, { body: { summary: "dentist" } }));
    const delta = await ok(call(fake, b, "GET", events(ALICE), { query: { syncToken: full.nextSyncToken } }));
    expect(delta.items).toHaveLength(1);
    expect(delta.items[0].id).toBe(secret.id);
    expect(delta.items[0]).not.toHaveProperty("summary");
    expect(delta.items[0].visibility).toBe("private");
  });
  describe("a content filter never reveals that a hidden event exists", () => {
    const filters: [string, Record<string, string>][] = [
      ["q", { q: "doctor" }],
      ["privateExtendedProperty", { privateExtendedProperty: "k=v" }],
      ["sharedExtendedProperty", { sharedExtendedProperty: "s=t" }],
    ];
    for (const [name, query] of filters) {
      it(`${name}: no match for a reader, a match for a writer`, async () => {
        const { fake, a, b, secret } = await aliceWithPrivate("reader");
        await ok(call(fake, a, "PATCH", `/calendars/primary/events/${secret.id}`, { body: { extendedProperties: { shared: { s: "t" } } } }));
        expect((await ok(call(fake, b, "GET", events(ALICE), { query }))).items).toEqual([]);
        await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writer" } }));
        expect((await ok(call(fake, b, "GET", events(ALICE), { query }))).items.map((e: Json) => e.id)).toEqual([secret.id]);
      });
    }

    it("the later pages of a filtered list drop it too", async () => {
      const { fake, a, b, secret } = await aliceWithPrivate("writerWithoutPrivateAccess");
      await insert(fake, a, timed("doctor's note", "2026-01-07T08:00:00Z", "2026-01-07T08:15:00Z"));
      const page1 = await ok(call(fake, b, "GET", events(ALICE), { query: { q: "doctor", maxResults: "1" } }));
      expect(page1.items.map((e: Json) => e.summary)).toEqual(["doctor's note"]);
      const page2 = await ok(call(fake, b, "GET", events(ALICE), { query: { pageToken: page1.nextPageToken, maxResults: "1" } }));
      expect(page2.items).toEqual([]);
      // An unfiltered list still shows it, as busy time.
      expect(byId(await ok(call(fake, b, "GET", events(ALICE))), secret.id)).not.toHaveProperty("summary");
    });
  });
});

describe("private recurring events", () => {
  it("hide every computed and stored instance of a private series from a reader", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const master = await insert(fake, a, {
      summary: "therapy",
      visibility: "private",
      start: { dateTime: "2026-01-05T09:00:00", timeZone: "UTC" },
      end: { dateTime: "2026-01-05T10:00:00", timeZone: "UTC" },
      recurrence: ["RRULE:FREQ=DAILY;COUNT=3"],
    });
    await ok(call(fake, a, "PATCH", `${events("primary")}/${master.id}_20260106T090000Z`, { body: { summary: "therapy (moved)", start: { dateTime: "2026-01-06T11:00:00Z" }, end: { dateTime: "2026-01-06T12:00:00Z" } } }));
    await share(fake, a, BOB, "reader");
    const listed = await ok(call(fake, b, "GET", events(ALICE), { query: { singleEvents: "true", timeMin: "2026-01-01T00:00:00Z", timeMax: "2026-02-01T00:00:00Z" } }));
    expect(listed.items).toHaveLength(3);
    for (const item of listed.items as Json[]) expect(item, item.id).not.toHaveProperty("summary");
    const one = await ok(call(fake, b, "GET", `${events(ALICE)}/${master.id}_20260107T090000Z`));
    expect(one).not.toHaveProperty("summary");
  });

  it("refuse a writer without private access a change to one instance of a private series", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    const master = await insert(fake, a, {
      summary: "therapy",
      visibility: "private",
      start: { dateTime: "2026-01-05T09:00:00", timeZone: "UTC" },
      end: { dateTime: "2026-01-05T10:00:00", timeZone: "UTC" },
      recurrence: ["RRULE:FREQ=DAILY;COUNT=3"],
    });
    await share(fake, a, BOB, "writerWithoutPrivateAccess");
    const res = await call(fake, b, "PATCH", `${events(ALICE)}/${master.id}_20260106T090000Z`, { body: { summary: "x" } });
    expect(res.status).toBe(403);
  });
});
