import { describe, expect, it } from "vitest";
import { createGraphAttendeesModule } from "../../../src/microsoft/attendees/index.ts";
import { graphDirectory } from "../../../src/microsoft/directory/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar } from "../../../src/microsoft/graph-calendar/index.ts";
import { graphMail } from "../../../src/microsoft/graph-mail/index.ts";
import { ALICE, BOB, CAROL, control, copies, copy, createEvent, DAVE, fullToken, getEvent, GINA, graph, makeFake, meeting, SEED, tracking } from "./helpers.ts";

const PROP = "String {00000000-0000-0000-0000-00000000d0d0} Name k";

async function cast() {
  const fake = await makeFake();
  return {
    fake,
    alice: await fullToken(fake, ALICE),
    dave: await fullToken(fake, DAVE),
    bob: await fullToken(fake, BOB),
    carol: await fullToken(fake, CAROL),
  };
}

describe("attendee copies on create", () => {
  it("gives every Microsoft attendee, in any tenant, their own copy linked by iCalUId", async () => {
    const { fake, alice, dave, bob, carol } = await cast();
    const org = await createEvent(
      fake,
      alice,
      meeting("Sync", [DAVE, BOB, CAROL, GINA, "ghost@contoso.test", ALICE], {
        body: { contentType: "text", content: "agenda" },
        location: { displayName: "Room 1" },
        categories: ["Blue"],
        showAs: "busy",
        isOnlineMeeting: true,
        singleValueExtendedProperties: [{ id: PROP, value: "mine" }],
      }),
    );
    expect(org).toMatchObject({ isOrganizer: true, responseStatus: { response: "organizer" } });
    for (const token of [dave, bob, carol]) {
      const c = await copy(fake, token, org.iCalUId);
      expect(c.id).not.toBe(org.id);
      expect(c).toMatchObject({
        iCalUId: org.iCalUId,
        subject: "Sync",
        bodyPreview: "agenda",
        start: org.start,
        end: org.end,
        location: { displayName: "Room 1" },
        isOrganizer: false,
        organizer: { emailAddress: { address: ALICE, name: "Alice Example" } },
        responseStatus: { response: "notResponded", time: "0001-01-01T00:00:00Z" },
        // Exchange files a new request as tentative until it is answered.
        showAs: "tentative",
        isCancelled: false,
        categories: [],
        isOnlineMeeting: true,
        onlineMeeting: { joinUrl: org.onlineMeeting.joinUrl },
      });
      expect(Object.values(tracking(c)).every((r) => r === "none")).toBe(true);
      expect(Object.keys(tracking(c))).toEqual(Object.keys(tracking(org)));
      const expanded = await graph(fake, "GET", `/me/events/${encodeURIComponent(c.id)}?$expand=${encodeURIComponent(`singleValueExtendedProperties($filter=id eq '${PROP}')`)}`, { token });
      expect(expanded.body).not.toHaveProperty("singleValueExtendedProperties");
    }
    // The organiser has one copy only, even when listed as an attendee.
    expect(await copies(fake, alice, org.iCalUId)).toHaveLength(1);
    expect(tracking(await getEvent(fake, alice, org.id))).toEqual({ [DAVE]: "none", [BOB]: "none", [CAROL]: "none", [GINA]: "none", "ghost@contoso.test": "none", [ALICE]: "none" });
  });

  it("makes no copies for an event without attendees, and none twice for a transactionId retry", async () => {
    const { fake, alice, dave } = await cast();
    const solo = await createEvent(fake, alice, meeting("Solo", []));
    expect(await copies(fake, dave, solo.iCalUId)).toEqual([]);
    const body = meeting("Retry", [DAVE], { transactionId: "tx-1" });
    const first = await createEvent(fake, alice, body);
    const again = await graph(fake, "POST", "/me/events", { token: alice, body });
    expect(again.body.id).toBe(first.id);
    expect(await copies(fake, dave, first.iCalUId)).toHaveLength(1);
  });

  it("an attendee's own changes to their copy stay in their mailbox", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Mine", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(c.id)}`, { token: dave, body: { categories: ["Red"], subject: "My name for it" } });
    expect(res.status).toBe(200);
    expect(await getEvent(fake, alice, org.id)).toMatchObject({ subject: "Mine", categories: [] });
  });
});

describe("organiser updates", () => {
  it("carry subject, body and location to every copy and keep the responses", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    await graph(fake, "POST", `/me/events/${encodeURIComponent(c.id)}/accept`, { token: dave, body: { sendResponse: true } });
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { subject: "Sync v2", location: { displayName: "Room 2" }, body: { contentType: "text", content: "new" } } });
    const after = await copy(fake, dave, org.iCalUId);
    expect(after).toMatchObject({ id: c.id, subject: "Sync v2", location: { displayName: "Room 2" }, bodyPreview: "new", responseStatus: { response: "accepted" }, showAs: "busy" });
    expect(tracking(await getEvent(fake, alice, org.id))).toEqual({ [DAVE]: "accepted" });
  });

  it("a time change moves every copy and resets the responses, as a new request does", async () => {
    const { fake, alice, dave, bob } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE, BOB]));
    for (const token of [dave, bob]) {
      const c = await copy(fake, token, org.iCalUId);
      await graph(fake, "POST", `/me/events/${encodeURIComponent(c.id)}/accept`, { token, body: { sendResponse: true } });
    }
    const moved = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, {
      token: alice,
      body: { start: { dateTime: "2026-01-08T14:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-08T15:00:00", timeZone: "UTC" } },
    });
    // The organiser's PATCH response already shows the reset tracking.
    expect(tracking(moved.body)).toEqual({ [DAVE]: "none", [BOB]: "none" });
    expect(moved.body.attendees[0].status.time).toBe("0001-01-01T00:00:00Z");
    for (const token of [dave, bob]) {
      expect(await copy(fake, token, org.iCalUId)).toMatchObject({
        start: { dateTime: "2026-01-08T14:00:00.0000000" },
        end: { dateTime: "2026-01-08T15:00:00.0000000" },
        responseStatus: { response: "notResponded", time: "0001-01-01T00:00:00Z" },
        showAs: "tentative",
      });
    }
  });

  it("with resetResponsesOnMove: false a time change keeps the responses", async () => {
    const fake = await makeFake(SEED, [entra, graphCalendar, graphDirectory, graphMail, createGraphAttendeesModule({ resetResponsesOnMove: false })]);
    const alice = await fullToken(fake, ALICE);
    const dave = await fullToken(fake, DAVE);
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    await graph(fake, "POST", `/me/events/${encodeURIComponent(c.id)}/accept`, { token: dave, body: {} });
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { start: { dateTime: "2026-01-08T09:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-08T10:00:00", timeZone: "UTC" } } });
    expect(tracking(await getEvent(fake, alice, org.id))).toEqual({ [DAVE]: "accepted" });
    expect(await copy(fake, dave, org.iCalUId)).toMatchObject({ start: { dateTime: "2026-01-08T09:00:00.0000000" }, responseStatus: { response: "accepted" }, showAs: "busy" });
  });

  it("an update brings a declined or deleted meeting back onto the attendee's calendar, unanswered", async () => {
    const { fake, alice, dave, bob } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE, BOB]));
    await graph(fake, "POST", `/me/events/${encodeURIComponent((await copy(fake, dave, org.iCalUId)).id)}/decline`, { token: dave, body: {} });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent((await copy(fake, bob, org.iCalUId)).id)}`, { token: bob });
    expect(await copies(fake, dave, org.iCalUId)).toEqual([]);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { subject: "Sync, take 2" } });
    for (const token of [dave, bob]) {
      expect(await copy(fake, token, org.iCalUId)).toMatchObject({ subject: "Sync, take 2", responseStatus: { response: "notResponded" }, showAs: "tentative" });
    }
    // A change that isn't the meeting's doesn't.
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent((await copy(fake, bob, org.iCalUId)).id)}`, { token: bob });
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { categories: ["x"] } });
    expect(await copies(fake, bob, org.iCalUId)).toEqual([]);
  });

  it("an organiser change that isn't the meeting's (categories, extended properties) leaves the copies alone", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const before = await copy(fake, dave, org.iCalUId);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { categories: ["Done"], singleValueExtendedProperties: [{ id: PROP, value: "x" }] } });
    expect((await copy(fake, dave, org.iCalUId)).changeKey).toBe(before.changeKey);
  });

  it("a removed attendee's copy is cancelled; an added one gets a copy; a re-added one gets theirs back", async () => {
    const { fake, alice, dave, bob } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const set = (list: string[]) =>
      graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { attendees: list.map((a) => ({ emailAddress: { address: a } })) } });
    await set([BOB]);
    expect(await copy(fake, dave, org.iCalUId)).toMatchObject({ isCancelled: true, subject: "Canceled: Sync" });
    expect(await copy(fake, bob, org.iCalUId)).toMatchObject({ isCancelled: false, responseStatus: { response: "notResponded" }, subject: "Sync" });
    await set([BOB, DAVE]);
    expect(await copy(fake, dave, org.iCalUId)).toMatchObject({ isCancelled: false, subject: "Sync", responseStatus: { response: "notResponded" }, showAs: "tentative" });
  });
});

describe("cancelling a meeting", () => {
  it("deleting the organiser's copy cancels every attendee copy, which stays on their calendar", async () => {
    const { fake, alice, dave, carol } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE, CAROL]));
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(org.id)}`, { token: alice })).status).toBe(204);
    for (const token of [dave, carol]) {
      expect(await copy(fake, token, org.iCalUId)).toMatchObject({ isCancelled: true, subject: "Canceled: Sync" });
    }
    // The attendee can delete it then.
    const c = await copy(fake, dave, org.iCalUId);
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(c.id)}`, { token: dave })).status).toBe(204);
  });

  it("POST /cancel removes the organiser's copy and cancels the attendees'", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    const refused = await graph(fake, "POST", `/me/events/${encodeURIComponent(c.id)}/cancel`, { token: dave, body: { comment: "no" } });
    expect(refused.status).toBe(400);
    const res = await graph(fake, "POST", `/me/events/${encodeURIComponent(org.id)}/cancel`, { token: alice, body: { comment: "Sorry" } });
    expect(res.status).toBe(202);
    expect(res.body).toBeNull();
    expect((await graph(fake, "GET", `/me/events/${encodeURIComponent(org.id)}`, { token: alice })).status).toBe(404);
    expect(await copy(fake, dave, org.iCalUId)).toMatchObject({ isCancelled: true });
    const bad = await graph(fake, "POST", `/me/events/${encodeURIComponent(org.id)}/cancel`, { token: alice, body: { comment: "again" } });
    expect(bad.status).toBe(404);
  });

  it("an attendee deleting their copy leaves the meeting alone", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(c.id)}`, { token: dave });
    expect(await getEvent(fake, alice, org.id)).toMatchObject({ subject: "Sync", isCancelled: false });
  });
});

describe("seed section graphAttendees", () => {
  it("seeds a meeting with its attendee copies, optionally with their responses", async () => {
    const fake = await makeFake({
      ...SEED,
      graphAttendees: {
        meetings: [
          {
            mailbox: ALICE,
            subject: "Seeded",
            start: { dateTime: "2026-01-07T09:00:00", timeZone: "UTC" },
            end: { dateTime: "2026-01-07T10:00:00", timeZone: "UTC" },
            attendees: [{ emailAddress: { address: DAVE } }, { emailAddress: { address: BOB } }],
            responses: { [DAVE]: "accepted" },
          },
        ],
      },
    });
    const alice = await fullToken(fake, ALICE);
    const org = (await graph(fake, "GET", "/me/events", { token: alice })).body.value[0];
    expect(tracking(org)).toEqual({ [DAVE]: "accepted", [BOB]: "none" });
    expect(await copy(fake, await fullToken(fake, DAVE), org.iCalUId)).toMatchObject({ responseStatus: { response: "accepted" }, showAs: "busy" });
    expect(await copy(fake, await fullToken(fake, BOB), org.iCalUId)).toMatchObject({ responseStatus: { response: "notResponded" } });
    const bad = await control(fake, "POST", "/seed", { graphAttendees: { meetings: [{ mailbox: ALICE, subject: "x", responses: { [DAVE]: "maybe" } }] } });
    expect(bad.status).toBeGreaterThanOrEqual(400);
  });
});

describe("snapshots", () => {
  it("keep attendee copies and the organiser's tracking across export and import", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    await graph(fake, "POST", `/me/events/${encodeURIComponent(c.id)}/accept`, { token: dave, body: { sendResponse: true } });
    const snap = fake.exportSnapshot();
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(org.id)}`, { token: alice });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(c.id)}`, { token: dave });
    expect(await copies(fake, dave, org.iCalUId)).toEqual([]);
    fake.importSnapshot(snap);
    expect(await copy(fake, dave, org.iCalUId)).toMatchObject({ id: c.id, isCancelled: false, responseStatus: { response: "accepted" }, showAs: "busy" });
    expect(tracking(await getEvent(fake, alice, org.id))).toEqual({ [DAVE]: "accepted" });
    // The restored copies still follow the organiser.
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { subject: "Sync again" } });
    expect((await copy(fake, dave, org.iCalUId)).subject).toBe("Sync again");
  });
});
