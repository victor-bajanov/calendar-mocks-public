import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { googleSharing } from "../../../src/google/sharing/index.ts";
import {
  ALICE,
  BOB,
  CAROL,
  GUEST,
  answer,
  call,
  control,
  get,
  googleError,
  insert,
  meeting,
  ok,
  patch,
  remove,
  status,
  timed,
  world,
  type Json,
} from "./helpers.ts";

describe("attendee copies", () => {
  it("puts a copy on each known attendee's primary calendar, with the same id and iCalUID", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    for (const [who, address] of [[w.bob, BOB], [w.carol, CAROL]] as const) {
      const copy = await get(w.fake, who, created.id);
      expect(copy.id).toBe(created.id);
      expect(copy.iCalUID).toBe(created.iCalUID);
      expect(copy.summary).toBe("Weekly sync");
      expect(copy.location).toBe("Room 1");
      expect(copy.start).toEqual(created.start);
      expect(copy.end).toEqual(created.end);
      expect(copy.sequence).toBe(created.sequence);
      expect(copy.organizer).toEqual({ email: ALICE });
      expect(copy.creator).toEqual({ email: ALICE });
      const self = (copy.attendees as Json[]).filter((a) => a.self);
      expect(self).toEqual([{ email: address, self: true, responseStatus: "needsAction" }]);
      expect(status(copy, ALICE)).toBe("accepted");
      expect(copy.attendees).toHaveLength(4);
    }
    // The organiser's own event is unchanged by the copies.
    expect(await get(w.fake, w.alice, created.id)).toEqual(created);
  });

  it("makes no copy for an event without attendees, for the organiser, or for an address no account holds", async () => {
    const w = await world();
    const plain = await insert(w.fake, w.alice, timed("Focus", "2026-01-07T11:00:00Z", "2026-01-07T12:00:00Z"));
    expect((await call(w.fake, w.bob, "GET", `/calendars/primary/events/${plain.id}`)).status).toBe(404);
    const solo = await insert(w.fake, w.alice, meeting({ attendees: [{ email: ALICE }, { email: GUEST }] }));
    const bobs = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events"));
    expect(bobs.items).toEqual([]);
    expect(w.changes.filter((c) => c.eventId === solo.id).map((c) => c.calendarId)).toEqual([ALICE]);
  });

  it("mirrors an organiser's update onto every copy, keeping each copy's own colour and private properties", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await ok(patch(w.fake, w.bob, created.id, { colorId: "5", extendedProperties: { private: { mine: "bob" } } }));
    await ok(patch(w.fake, w.alice, created.id, { summary: "Weekly sync (moved room)", location: "Room 2", extendedProperties: { shared: { k: "v" } } }));
    const bobs = await get(w.fake, w.bob, created.id);
    expect(bobs.summary).toBe("Weekly sync (moved room)");
    expect(bobs.location).toBe("Room 2");
    expect(bobs.sequence).toBe(1);
    expect(bobs.colorId).toBe("5");
    expect(bobs.extendedProperties).toEqual({ private: { mine: "bob" }, shared: { k: "v" } });
    const carols = await get(w.fake, w.carol, created.id);
    expect(carols.colorId).toBeUndefined();
    expect(carols.extendedProperties).toEqual({ shared: { k: "v" } });
    // The organiser's private properties stay on the organiser's copy.
    await ok(patch(w.fake, w.alice, created.id, { extendedProperties: { private: { org: "only" } } }));
    expect((await get(w.fake, w.bob, created.id)).extendedProperties.private).toEqual({ mine: "bob" });
  });

  it("cancels a removed attendee's copy, and a re-invite brings it back", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await ok(patch(w.fake, w.alice, created.id, { attendees: [{ email: ALICE }, { email: CAROL }] }));
    expect((await get(w.fake, w.bob, created.id)).status).toBe("cancelled");
    expect((await get(w.fake, w.carol, created.id)).status).toBe("confirmed");
    const listed = await ok(call(w.fake, w.bob, "GET", "/calendars/primary/events"));
    expect(listed.items).toEqual([]);
    await ok(patch(w.fake, w.alice, created.id, { attendees: [{ email: ALICE }, { email: CAROL }, { email: BOB }] }));
    const back = await get(w.fake, w.bob, created.id);
    expect(back.status).toBe("confirmed");
    expect(status(back, BOB)).toBe("needsAction");
  });

  it("cancels every copy when the organiser deletes the event", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await ok(remove(w.fake, w.alice, created.id), 204);
    expect((await get(w.fake, w.bob, created.id)).status).toBe("cancelled");
    expect((await get(w.fake, w.carol, created.id)).status).toBe("cancelled");
    expect((await call(w.fake, w.bob, "PATCH", `/calendars/primary/events/${created.id}`, { body: { colorId: "2" } })).status).toBe(410);
  });

  it("leaves an attendee's own event alone when it already has the meeting's id", async () => {
    const w = await world();
    const bobs = await insert(w.fake, w.bob, timed("Bob's own", "2026-01-08T09:00:00Z", "2026-01-08T10:00:00Z", { id: "sameid0001" }));
    await insert(w.fake, w.alice, meeting({ id: "sameid0001" }));
    expect(await get(w.fake, w.bob, "sameid0001")).toEqual(bobs);
    // Carol still gets hers.
    expect((await get(w.fake, w.carol, "sameid0001")).summary).toBe("Weekly sync");
  });

  it("copies a seeded meeting once the seed commits", async () => {
    const w = await world({
      seed: {
        googleCalendar: {
          events: [{ calendar: ALICE, id: "seededmeet1", ...meeting() }],
        },
      },
    });
    const copy = await get(w.fake, w.bob, "seededmeet1");
    expect(copy.organizer).toEqual({ email: ALICE });
    expect(status(copy, BOB)).toBe("needsAction");
  });

  it("shows the meeting as busy in the attendee's free/busy until they decline", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const fb = () =>
      ok(call(w.fake, w.bob, "POST", "/freeBusy", { body: { timeMin: "2026-01-07T00:00:00Z", timeMax: "2026-01-08T00:00:00Z", items: [{ id: "primary" }] } }));
    expect((await fb()).calendars.primary.busy).toEqual([{ start: "2026-01-07T09:00:00Z", end: "2026-01-07T10:00:00Z" }]);
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "declined") }));
    expect((await fb()).calendars.primary.busy).toEqual([]);
  });

  it("is exported from the package", () => {
    expect(pkg.googleAttendees.name).toBe("google.attendees");
    expect(pkg.GOOGLE_ATTENDEE_NOTIFICATIONS_OUTBOX).toBe("google.attendees");
  });
});

describe("RSVP by patch", () => {
  it("propagates an attendee's answer to the organiser's event and the other copies", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.bob, created.id);
    const res = await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted", { comment: "See you" }) }));
    expect(status(res, BOB)).toBe("accepted");
    const organisers = await get(w.fake, w.alice, created.id);
    expect((organisers.attendees as Json[]).find((a) => a.email === BOB)).toEqual({ email: BOB, responseStatus: "accepted", comment: "See you" });
    expect(organisers.sequence).toBe(0);
    expect(status(await get(w.fake, w.carol, created.id), BOB)).toBe("accepted");
    expect(status(await get(w.fake, w.bob, created.id), BOB)).toBe("accepted");
  });

  it("takes an answer through a full update (PUT) too", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.carol, created.id);
    await ok(call(w.fake, w.carol, "PUT", `/calendars/primary/events/${created.id}`, { body: { ...copy, attendees: answer(copy, CAROL, "tentative") } }));
    expect(status(await get(w.fake, w.alice, created.id), CAROL)).toBe("tentative");
  });

  it("ignores stale answers of other attendees in a guest's write", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const stale = await get(w.fake, w.bob, created.id);
    const carols = await get(w.fake, w.carol, created.id);
    await ok(patch(w.fake, w.carol, created.id, { attendees: answer(carols, CAROL, "accepted") }));
    const res = await ok(patch(w.fake, w.bob, created.id, { attendees: answer(stale, BOB, "declined") }));
    expect(status(res, CAROL)).toBe("accepted");
    const organisers = await get(w.fake, w.alice, created.id);
    expect(status(organisers, CAROL)).toBe("accepted");
    expect(status(organisers, BOB)).toBe("declined");
  });

  it("keeps a known guest's answer when the organiser writes back a stale one", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted") }));
    // Alice's client still holds the pre-answer list and sends it back with a new title.
    const res = await ok(call(w.fake, w.alice, "PUT", `/calendars/primary/events/${created.id}`, { body: { ...created, summary: "Renamed" } }));
    expect(status(res, BOB)).toBe("accepted");
    expect(status(await get(w.fake, w.carol, created.id), BOB)).toBe("accepted");
    // An external guest's status is the organiser's to set.
    const ext = await ok(patch(w.fake, w.alice, created.id, { attendees: answer(res, GUEST, "accepted") }));
    expect(status(ext, GUEST)).toBe("accepted");
  });

  it("treats a guest deleting their copy as declining, and keeps the copy gone across organiser updates", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    await ok(remove(w.fake, w.bob, created.id), 204);
    expect(status(await get(w.fake, w.alice, created.id), BOB)).toBe("declined");
    expect(status(await get(w.fake, w.carol, created.id), BOB)).toBe("declined");
    await ok(patch(w.fake, w.alice, created.id, { summary: "Renamed", start: { dateTime: "2026-01-07T13:00:00Z" }, end: { dateTime: "2026-01-07T14:00:00Z" } }));
    const bobs = await get(w.fake, w.bob, created.id);
    expect(bobs.status).toBe("cancelled");
    expect(status(await get(w.fake, w.alice, created.id), BOB)).toBe("declined");
  });

  it("lets a guest change only their own answer and copy-local fields (guestsCanModify false)", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.bob, created.id);
    const forbidden = googleError(403, "forbiddenForNonOrganizer", "Shared properties can only be changed by the organizer of the event.", "calendar");
    const refused: Json[] = [
      { summary: "Mine now" },
      { location: "Elsewhere" },
      { start: { dateTime: "2026-01-07T11:00:00Z" }, end: { dateTime: "2026-01-07T12:00:00Z" } },
      { attendees: [...(copy.attendees as Json[]), { email: "extra@example.test" }] },
      { attendees: (copy.attendees as Json[]).filter((a) => a.email !== CAROL) },
      { extendedProperties: { shared: { k: "v" } } },
      { visibility: "private" },
    ];
    for (const body of refused) {
      const res = await patch(w.fake, w.bob, created.id, body);
      expect(res.status, JSON.stringify(body)).toBe(403);
      expect(await res.json()).toEqual(forbidden);
    }
    expect(await get(w.fake, w.bob, created.id)).toEqual(copy);
    // Copy-local fields and an echo of the organiser's fields are fine.
    const fine = await ok(patch(w.fake, w.bob, created.id, { colorId: "3", transparency: "transparent", summary: copy.summary, start: copy.start }));
    expect(fine.colorId).toBe("3");
    expect(fine.transparency).toBe("transparent");
    expect((await get(w.fake, w.alice, created.id)).transparency).toBeUndefined();
  });

  it("takes an answer a delegate with writer access makes on the guest's calendar, as the guest's", async () => {
    const w = await world({ modules: [googleSharing] });
    const created = await insert(w.fake, w.alice, meeting());
    await ok(call(w.fake, w.bob, "POST", "/calendars/primary/acl", { body: { role: "writer", scope: { type: "user", value: CAROL } } }));
    const viaCarol = await get(w.fake, w.carol, created.id, BOB);
    expect((await call(w.fake, w.carol, "PATCH", `/calendars/${encodeURIComponent(BOB)}/events/${created.id}`, { body: { summary: "x" } })).status).toBe(403);
    await ok(call(w.fake, w.carol, "PATCH", `/calendars/${encodeURIComponent(BOB)}/events/${created.id}`, { body: { attendees: answer(viaCarol, BOB, "accepted") } }));
    expect(status(await get(w.fake, w.alice, created.id), BOB)).toBe("accepted");
    expect(status(await get(w.fake, w.carol, created.id), CAROL)).toBe("needsAction");
  });

  it("answers 501 for a guest's change to an event with guestsCanModify true", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting({ guestsCanModify: true }));
    const res = await patch(w.fake, w.bob, created.id, { summary: "Edited by a guest" });
    expect(res.status).toBe(501);
    expect(((await res.json()) as Json).error).toBe("fake_unimplemented");
  });

  it("leaves a guest's request the Calendar module refuses to that module", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    expect((await call(w.fake, null, "PATCH", `/calendars/primary/events/${created.id}`, { body: { summary: "x" } })).status).toBe(401);
    const bad = await patch(w.fake, w.bob, created.id, { colorId: "99" });
    expect(bad.status).toBe(400);
  });
});

describe("a move", () => {
  it("resets every guest's answer to needsAction on a time change, and keeps them on other changes", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted") }));
    await ok(patch(w.fake, w.alice, created.id, { location: "Room 9" }));
    expect(status(await get(w.fake, w.alice, created.id), BOB)).toBe("accepted");

    const moved = await ok(patch(w.fake, w.alice, created.id, { start: { dateTime: "2026-01-07T15:00:00Z" }, end: { dateTime: "2026-01-07T16:00:00Z" } }));
    expect(status(moved, BOB)).toBe("needsAction");
    expect(status(moved, ALICE)).toBe("accepted");
    const bobs = await get(w.fake, w.bob, created.id);
    expect(status(bobs, BOB)).toBe("needsAction");
    expect(bobs.start).toEqual({ dateTime: "2026-01-07T15:00:00Z" });
  });

  it("keeps the answers on a time change with the rsvp_kept_on_time_change quirk", async () => {
    const w = await world();
    await ok(control(w.fake, "PUT", "/__fake/quirks", { quirks: [{ name: "rsvp_kept_on_time_change" }] }));
    const created = await insert(w.fake, w.alice, meeting());
    const copy = await get(w.fake, w.bob, created.id);
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted") }));
    const moved = await ok(patch(w.fake, w.alice, created.id, { start: { dateTime: "2026-01-07T15:00:00Z" }, end: { dateTime: "2026-01-07T16:00:00Z" } }));
    expect(status(moved, BOB)).toBe("accepted");
  });
});

describe("snapshots", () => {
  it("round-trip the meetings, so answers still propagate after an import", async () => {
    const w = await world();
    const created = await insert(w.fake, w.alice, meeting());
    const snap = await ok(control(w.fake, "GET", "/__fake/snapshot"));
    await ok(remove(w.fake, w.alice, created.id), 204);
    await ok(control(w.fake, "PUT", "/__fake/snapshot", snap));
    const copy = await get(w.fake, w.bob, created.id);
    expect(copy.status).toBe("confirmed");
    await ok(patch(w.fake, w.bob, created.id, { attendees: answer(copy, BOB, "accepted") }));
    expect(status(await get(w.fake, w.alice, created.id), BOB)).toBe("accepted");
    expect(status(await get(w.fake, w.carol, created.id), BOB)).toBe("accepted");
  });
});
