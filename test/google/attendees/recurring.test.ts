import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, call, get, insert, notifications, ok, patch, remove, status, world, type Json } from "./helpers.ts";

/** Alice's weekly Wednesday sync with Bob and Carol, 09:00-10:00 UTC from Jan 7, four times. */
function series(): Json {
  return {
    summary: "Weekly sync",
    start: { dateTime: "2026-01-07T09:00:00", timeZone: "UTC" },
    end: { dateTime: "2026-01-07T10:00:00", timeZone: "UTC" },
    recurrence: ["RRULE:FREQ=WEEKLY;COUNT=4"],
    attendees: [{ email: ALICE, responseStatus: "accepted" }, { email: BOB }, { email: CAROL }],
  };
}

const JAN = { timeMin: "2026-01-01T00:00:00Z", timeMax: "2026-02-01T00:00:00Z", singleEvents: "true", orderBy: "startTime" };

async function instances(fake: Parameters<typeof call>[0], t: string, showDeleted = false): Promise<Json[]> {
  const body = await ok(call(fake, t, "GET", "/calendars/primary/events", { query: { ...JAN, ...(showDeleted ? { showDeleted: "true" } : {}) } }));
  return body.items as Json[];
}

describe("recurring meetings: attendee copies", () => {
  it("copies the series to each guest, whose calendar expands it", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    const copy = await get(w.fake, w.bob, master.id);
    expect(copy.recurrence).toEqual(["RRULE:FREQ=WEEKLY;COUNT=4"]);
    expect((await instances(w.fake, w.bob)).map((e) => e.id)).toEqual([
      `${master.id}_20260107T090000Z`,
      `${master.id}_20260114T090000Z`,
      `${master.id}_20260121T090000Z`,
      `${master.id}_20260128T090000Z`,
    ]);
  });

  it("moves one instance on every guest's calendar, resetting their answer for it", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    await ok(patch(w.fake, w.bob, master.id, { attendees: (await get(w.fake, w.bob, master.id)).attendees.map((a: Json) => (a.email === BOB ? { ...a, responseStatus: "accepted" } : a)) }));
    const id = `${master.id}_20260114T090000Z`;
    await ok(patch(w.fake, w.alice, id, { start: { dateTime: "2026-01-14T15:00:00Z" }, end: { dateTime: "2026-01-14T16:00:00Z" } }, { sendUpdates: "all" }));
    for (const t of [w.bob, w.carol]) {
      const moved = (await instances(w.fake, t)).find((e) => e.id === id)!;
      expect(moved).toMatchObject({ recurringEventId: master.id, start: { dateTime: "2026-01-14T15:00:00Z" } });
    }
    const bobs = await instances(w.fake, w.bob);
    expect(status(bobs.find((e) => e.id === id)!, BOB)).toBe("needsAction");
    expect(status(bobs.find((e) => e.id === `${master.id}_20260121T090000Z`)!, BOB)).toBe("accepted");
  });

  it("cancels one instance on every guest's calendar", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    const id = `${master.id}_20260121T090000Z`;
    await ok(remove(w.fake, w.alice, id, { sendUpdates: "all" }), 204);
    for (const t of [w.bob, w.carol]) {
      expect((await instances(w.fake, t)).map((e) => e.id)).not.toContain(id);
      expect((await instances(w.fake, t, true)).find((e) => e.id === id)).toMatchObject({ status: "cancelled", recurringEventId: master.id });
    }
  });

  it("refuses a guest's write to one instance of their copy (501)", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    const res = await patch(w.fake, w.bob, `${master.id}_20260114T090000Z`, { attendees: [{ email: BOB, responseStatus: "declined" }] });
    expect(res.status).toBe(501);
  });

  it("refuses a guest's change to the series' recurrence (403), as to any organiser field", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    const res = await patch(w.fake, w.bob, master.id, { recurrence: ["RRULE:FREQ=WEEKLY;COUNT=2"] });
    expect(res.status).toBe(403);
  });

  it("tells guests about an instance's first change only when it changes what they see", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    const sent = async () => (await notifications(w.fake)).filter((n) => n.kind === "update").map((n) => n.to).sort();
    await ok(patch(w.fake, w.alice, `${master.id}_20260114T090000Z`, { extendedProperties: { private: { k: "v" } } }, { sendUpdates: "all" }));
    expect(await sent()).toEqual([]);
    await ok(patch(w.fake, w.alice, `${master.id}_20260121T090000Z`, { summary: "Sync (moved room)" }, { sendUpdates: "all" }));
    expect(await sent()).toEqual([BOB, CAROL]);
  });

  it("refuses a guest's delete of one computed instance of their copy (501)", async () => {
    const w = await world();
    const master = await insert(w.fake, w.alice, series());
    expect((await remove(w.fake, w.bob, `${master.id}_20260114T090000Z`)).status).toBe(501);
    expect((await instances(w.fake, w.bob)).map((e) => e.id)).toContain(`${master.id}_20260114T090000Z`);
  });
});
