import { describe, expect, it } from "vitest";
import { ALICE, copy, createEvent, DAVE, fullToken, graph, makeFake, meeting, respond } from "./helpers.ts";

const JAN = "startDateTime=2026-01-01T00:00:00Z&endDateTime=2026-02-01T00:00:00Z";

/** Weekly on Wednesdays, four times from Jan 7. */
const RECURRENCE = { pattern: { type: "weekly", interval: 1, daysOfWeek: ["wednesday"] }, range: { type: "numbered", startDate: "2026-01-07", numberOfOccurrences: 4 } };

/** Alice's weekly Wednesday sync with Dave, four times from Jan 7, 09:00-10:00 UTC. */
function series() {
  return meeting("Sync", [DAVE], { recurrence: RECURRENCE });
}

async function cast() {
  const fake = await makeFake();
  return { fake, alice: await fullToken(fake, ALICE), dave: await fullToken(fake, DAVE) };
}

async function view(fake: Awaited<ReturnType<typeof makeFake>>, token: string): Promise<any[]> {
  const res = await graph(fake, "GET", `/me/calendarView?${JAN}`, { token });
  expect(res.status).toBe(200);
  return res.body.value;
}

describe("recurring meetings: attendee copies", () => {
  it("copies the series to the attendee, whose calendar shows its occurrences", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, series());
    const c = await copy(fake, dave, org.iCalUId);
    expect(c).toMatchObject({ type: "seriesMaster", isOrganizer: false, recurrence: { pattern: { type: "weekly", daysOfWeek: ["wednesday"] } } });
    const theirs = await view(fake, dave);
    const mine = await view(fake, alice);
    expect(theirs.map((e) => e.start.dateTime)).toEqual(mine.map((e) => e.start.dateTime));
    // One meeting: each occurrence's iCalUId is the same in both mailboxes.
    expect(theirs.map((e) => e.iCalUId)).toEqual(mine.map((e) => e.iCalUId));
    expect(theirs.every((e) => e.type === "occurrence" && e.seriesMasterId === c.id)).toBe(true);
  });

  it("moves one occurrence in the attendee's mailbox too, without a second copy", async () => {
    const { fake, alice, dave } = await cast();
    await createEvent(fake, alice, series());
    const second = (await view(fake, alice))[1];
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(second.id)}`, {
      token: alice,
      body: { start: { dateTime: "2026-01-14T15:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-14T16:00:00", timeZone: "UTC" } },
    });
    expect(res.status).toBe(200);
    const theirs = await view(fake, dave);
    expect(theirs).toHaveLength(4);
    const moved = theirs.find((e) => e.iCalUId === second.iCalUId);
    expect(moved).toMatchObject({ type: "exception", start: { dateTime: "2026-01-14T15:00:00.0000000" }, responseStatus: { response: "notResponded" } });
  });

  it("cancels one occurrence in the attendee's mailbox", async () => {
    const { fake, alice, dave } = await cast();
    await createEvent(fake, alice, series());
    const third = (await view(fake, alice))[2];
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(third.id)}`, { token: alice })).status).toBe(204);
    const theirs = (await view(fake, dave)).find((e) => e.iCalUId === third.iCalUId);
    expect(theirs).toMatchObject({ isCancelled: true, subject: "Canceled: Sync" });
  });

  it("lets the attendee answer one occurrence", async () => {
    const { fake, alice, dave } = await cast();
    await createEvent(fake, alice, series());
    const first = (await view(fake, dave))[0];
    expect((await respond(fake, dave, first.id, "accept")).status).toBe(202);
    expect((await view(fake, dave))[0]).toMatchObject({ type: "exception", responseStatus: { response: "accepted" } });
    const org = (await view(fake, alice))[0];
    expect(org.attendees.find((a: any) => a.emailAddress.address === DAVE).status.response).toBe("accepted");
  });

  it("turns a single meeting into a series on the attendee's side too, and follows its occurrences", async () => {
    const { fake, alice, dave } = await cast();
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    expect((await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { recurrence: RECURRENCE } })).status).toBe(200);
    expect((await view(fake, dave)).map((e) => e.type)).toEqual(["occurrence", "occurrence", "occurrence", "occurrence"]);
    const second = (await view(fake, alice))[1];
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(second.id)}`, {
      token: alice,
      body: { start: { dateTime: "2026-01-14T15:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-14T16:00:00", timeZone: "UTC" } },
    });
    const theirs = await view(fake, dave);
    expect(theirs).toHaveLength(4);
    expect(theirs.find((e) => e.iCalUId === second.iCalUId)).toMatchObject({ type: "exception", start: { dateTime: "2026-01-14T15:00:00.0000000" } });
  });

  async function withExceptions() {
    const c = await cast();
    const org = await createEvent(c.fake, c.alice, series());
    const first = (await view(c.fake, c.dave))[0];
    expect((await respond(c.fake, c.dave, first.id, "accept")).status).toBe(202);
    const second = (await view(c.fake, c.alice))[1];
    expect((await graph(c.fake, "PATCH", `/me/events/${encodeURIComponent(second.id)}`, { token: c.alice, body: { subject: "Sync (moved room)" } })).status).toBe(200);
    expect((await view(c.fake, c.dave)).filter((e) => e.type === "exception")).toHaveLength(2);
    return { ...c, org };
  }

  const allCancelled = (items: any[]) => {
    expect(items).toHaveLength(4);
    for (const e of items) {
      expect(e.isCancelled, e.id).toBe(true);
      expect(e.subject.startsWith("Canceled: "), e.subject).toBe(true);
    }
  };

  it("cancels the attendee's exceptions too when the organiser deletes the series", async () => {
    const { fake, alice, dave, org } = await withExceptions();
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(org.id)}`, { token: alice })).status).toBe(204);
    allCancelled(await view(fake, dave));
  });

  it("cancels the attendee's exceptions too when they are removed from the series", async () => {
    const { fake, alice, dave, org } = await withExceptions();
    expect((await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { attendees: [] } })).status).toBe(200);
    allCancelled(await view(fake, dave));
  });
});
