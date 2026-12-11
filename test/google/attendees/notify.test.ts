import { describe, expect, it } from "vitest";
import {
  ALICE,
  BOB,
  CAROL,
  GUEST,
  START,
  answer,
  call,
  control,
  get,
  insert,
  meeting,
  notifications,
  ok,
  patch,
  pushes,
  remove,
  watch,
  world,
  type Json,
} from "./helpers.ts";

/** The notifications as (kind, recipient) pairs. */
const who = (list: Json[]): [string, string][] => list.map((n) => [n.kind, n.to]);

describe("sendUpdates notifications", () => {
  it("records an invitation to every guest but the organiser with sendUpdates=all", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting(), "primary", { sendUpdates: "all" });
    const sent = await notifications(w.fake);
    expect(who(sent)).toEqual([
      ["invitation", BOB],
      ["invitation", CAROL],
      ["invitation", GUEST],
    ]);
    expect(sent[0]).toEqual({
      id: expect.any(String),
      at: new Date(START).toISOString(),
      kind: "invitation",
      method: "REQUEST",
      from: ALICE,
      to: BOB,
      organizer: ALICE,
      calendarId: ALICE,
      eventId: created.id,
      iCalUID: created.iCalUID,
      summary: "Weekly sync",
      start: "2026-01-07T09:00:00.000Z",
      end: "2026-01-07T10:00:00.000Z",
      sequence: 0,
      sendUpdates: "all",
    });
  });

  it("notifies only guests without a Google account with externalOnly", async () => {
    const w = await world();
    await insert(w.fake, w.alice, meeting(), "primary", { sendUpdates: "externalOnly" });
    expect(who(await notifications(w.fake))).toEqual([["invitation", GUEST]]);
  });

  it("records nothing with sendUpdates=none or without sendUpdates", async () => {
    const w = await world();
    const a = await insert(w.fake, w.alice, meeting(), "primary", { sendUpdates: "none" });
    const b = await insert(w.fake, w.alice, meeting());
    await ok(patch(w.fake, w.alice, a.id, { summary: "x" }));
    await ok(remove(w.fake, w.alice, b.id), 204);
    expect(await notifications(w.fake)).toEqual([]);
  });

  it("on an update: invites the added, cancels for the removed, updates the rest", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting({ attendees: [{ email: BOB }, { email: CAROL }] }));
    await ok(
      patch(w.fake, w.alice, created.id, { summary: "New title", attendees: [{ email: BOB }, { email: GUEST }] }, { sendUpdates: "all" }),
    );
    const sent = await notifications(w.fake);
    expect(who(sent)).toEqual([
      ["update", BOB],
      ["invitation", GUEST],
      ["cancellation", CAROL],
    ]);
    expect(sent.find((n) => n.kind === "cancellation")!.method).toBe("CANCEL");
    expect(sent[0]!.summary).toBe("New title");
  });

  it("sends no update for a change only the organiser's copy shows", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await ok(patch(w.fake, w.alice, created.id, { colorId: "4", extendedProperties: { private: { a: "b" } } }, { sendUpdates: "all" }));
    expect(await notifications(w.fake)).toEqual([]);
  });

  it("sends cancellations when the organiser deletes with sendUpdates", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await ok(remove(w.fake, w.alice, created.id, { sendUpdates: "externalOnly" }), 204);
    expect(who(await notifications(w.fake))).toEqual([["cancellation", GUEST]]);
  });

  it("sends the organiser a reply when a guest answers with sendUpdates=all", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "tentative") }, { sendUpdates: "all" }));
    const sent = await notifications(w.fake);
    expect(who(sent)).toEqual([["reply", ALICE]]);
    expect(sent[0]).toMatchObject({ method: "REPLY", from: BOB, to: ALICE, responseStatus: "tentative", eventId: created.id });
    // An answer that doesn't change anything sends nothing more.
    await ok(patch(w.fake, w.bob, created.id, { colorId: "2" }, { sendUpdates: "all" }));
    expect(await notifications(w.fake)).toHaveLength(1);
  });

  it("is cleared by a reset", async () => {
    const w = await world();
    await insert(w.fake, w.alice, meeting(), "primary", { sendUpdates: "all" });
    await ok(control(w.fake, "POST", "/__fake/reset", {}));
    expect(await notifications(w.fake)).toEqual([]);
  });
});

describe("change log and pushes", () => {
  it("pushes to the attendee's channel when the organiser creates and moves the meeting", async () => {
    const w = await world();
    await watch(w.fake, w.bob, "bob-chan");
    expect((await pushes(w)).map((p) => p.headers["x-goog-resource-state"])).toEqual(["sync"]);
    const created = await insert(w.fake, w.alice, meeting());
    expect((await pushes(w)).map((p) => [p.headers["x-goog-channel-id"], p.headers["x-goog-resource-state"]])).toEqual([["bob-chan", "exists"]]);
    await ok(patch(w.fake, w.alice, created.id, { start: { dateTime: "2026-01-07T15:00:00Z" }, end: { dateTime: "2026-01-07T16:00:00Z" } }));
    expect((await pushes(w)).map((p) => p.headers["x-goog-channel-id"])).toEqual(["bob-chan"]);
  });

  it("pushes to the organiser's channel when a guest answers", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await watch(w.fake, w.alice, "alice-chan");
    await pushes(w);
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted") }));
    expect((await pushes(w)).map((p) => [p.headers["x-goog-channel-id"], p.headers["x-goog-resource-state"]])).toEqual([["alice-chan", "exists"]]);
  });

  it("serves the attendee's copy through incremental sync", async () => {
    const w = await world();
    const first = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events"));
    const created = await insert(w.fake, w.alice, meeting());
    const next = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events", { query: { syncToken: first.nextSyncToken } }));
    expect(next.items.map((e: Json) => [e.id, e.status])).toEqual([[created.id, "confirmed"]]);
    await ok(remove(w.fake, w.alice, created.id), 204);
    const last = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events", { query: { syncToken: next.nextSyncToken } }));
    expect(last.items.map((e: Json) => [e.id, e.status])).toEqual([[created.id, "cancelled"]]);
  });

  it("cancels the attendees' copies, through their sync, when the organiser's account is deleted", async () => {
    const w = await world();
    const first = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events"));
    const created = await insert(w.fake, w.alice, meeting());
    const next = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events", { query: { syncToken: first.nextSyncToken } }));
    expect(next.items.map((e: Json) => [e.id, e.status])).toEqual([[created.id, "confirmed"]]);
    expect((await control(w.fake, "POST", "/__fake/accounts/delete", { address: ALICE })).status).toBe(200);
    const last = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events", { query: { syncToken: next.nextSyncToken } }));
    expect(last.items.map((e: Json) => [e.id, e.status])).toEqual([[created.id, "cancelled"]]);
    const full = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events"));
    expect(full.items).toEqual([]);
  });

  it("writes each calendar exactly once per change, however the propagation nests", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    expect(w.changes.splice(0).map((c) => [c.calendarId, c.kind])).toEqual([
      [ALICE, "create"],
      [BOB, "create"],
      [CAROL, "create"],
    ]);
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted") }));
    const rsvp = w.changes.splice(0).map((c) => [c.calendarId, c.kind]);
    expect(rsvp).toHaveLength(3);
    expect(rsvp).toEqual(expect.arrayContaining([[BOB, "update"], [ALICE, "update"], [CAROL, "update"]]));
    await ok(patch(w.fake, w.alice, created.id, { summary: "Renamed" }));
    expect(w.changes.splice(0).map((c) => [c.calendarId, c.kind])).toEqual([
      [ALICE, "update"],
      [BOB, "update"],
      [CAROL, "update"],
    ]);
    // A change only the organiser's copy shows touches no other calendar.
    await ok(patch(w.fake, w.alice, created.id, { colorId: "7" }));
    expect(w.changes.splice(0).map((c) => c.calendarId)).toEqual([ALICE]);
  });

  it("carries the request's actor and sendUpdates on the propagated changes", async () => {
    const w = await world();
    await insert(w.fake, w.alice, meeting(), "primary", { sendUpdates: "none" });
    const bobs = w.changes.find((c) => c.calendarId === BOB)!;
    expect(bobs.sendUpdates).toBe("none");
    expect(bobs.actorRef).toBe(w.changes[0]!.actorRef);
    expect(bobs.actorRef).not.toBeNull();
  });
});
