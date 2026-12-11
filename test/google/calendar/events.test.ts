import { describe, expect, it } from "vitest";
import { ALICE, advance, call, googleError, insert, ok, seed, setup, timed, token } from "./helpers.ts";

describe("events.insert", () => {
  it("creates an event with Google's resource shape", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("Focus", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect(ev).toMatchObject({
      kind: "calendar#event",
      status: "confirmed",
      created: "2026-01-06T10:00:00.000Z",
      updated: "2026-01-06T10:00:00.000Z",
      summary: "Focus",
      creator: { email: ALICE, self: true },
      organizer: { email: ALICE, self: true },
      start: { dateTime: "2026-01-07T09:00:00Z" },
      end: { dateTime: "2026-01-07T10:00:00Z" },
      sequence: 0,
      reminders: { useDefault: true },
      eventType: "default",
    });
    expect(ev.id).toMatch(/^[a-v0-9]{26}$/);
    expect(ev.iCalUID).toBe(`${ev.id}@google.com`);
    expect(ev.etag).toMatch(/^"\d+"$/);
    expect(ev.htmlLink).toMatch(/^https:\/\/www\.google\.com\/calendar\/event\?eid=[A-Za-z0-9+/]+$/);
    expect(ev).not.toHaveProperty("transparency");
    expect(ev).not.toHaveProperty("visibility");
    expect(ev).not.toHaveProperty("extendedProperties");
  });

  it("stores the optional fields consumers write", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(
      fake,
      a,
      timed("Block", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", {
        description: "notes",
        location: "Room 1",
        colorId: "5",
        transparency: "transparent",
        visibility: "private",
        guestsCanModify: true,
        extendedProperties: { private: { k1: "v1" }, shared: { s1: "x" } },
        attendees: [{ email: "Carol@Example.test" }, { email: ALICE, optional: true }],
      }),
    );
    expect(ev).toMatchObject({
      description: "notes",
      location: "Room 1",
      colorId: "5",
      transparency: "transparent",
      visibility: "private",
      guestsCanModify: true,
      extendedProperties: { private: { k1: "v1" }, shared: { s1: "x" } },
      attendees: [
        { email: "carol@example.test", responseStatus: "needsAction" },
        { email: ALICE, optional: true, organizer: true, self: true, responseStatus: "needsAction" },
      ],
    });
  });

  it("renders times in the calendar's time zone, or the event's own", async () => {
    const fake = await setup({ googleCalendar: { calendars: [{ account: ALICE, timeZone: "Australia/Sydney" }] } });
    const a = await token(fake, ALICE);
    const plain = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00.000Z"));
    expect(plain.start).toEqual({ dateTime: "2026-01-07T20:00:00+11:00" });
    expect(plain.end).toEqual({ dateTime: "2026-01-07T21:00:00+11:00" });

    const zoned = await insert(fake, a, {
      summary: "y",
      start: { dateTime: "2026-01-07T09:00:00", timeZone: "America/New_York" },
      end: { dateTime: "2026-07-07T09:30:00", timeZone: "America/New_York" },
    });
    expect(zoned.start).toEqual({ dateTime: "2026-01-07T09:00:00-05:00", timeZone: "America/New_York" });
    expect(zoned.end).toEqual({ dateTime: "2026-07-07T09:30:00-04:00", timeZone: "America/New_York" });
  });

  it("models all-day events", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, { summary: "Off", start: { date: "2026-01-08" }, end: { date: "2026-01-09" } });
    expect(ev.start).toEqual({ date: "2026-01-08" });
    expect(ev.end).toEqual({ date: "2026-01-09" });
  });

  it("refuses invalid times as Google does", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const post = (body: unknown) => call(fake, a, "POST", "/calendars/primary/events", { body });

    const noStart = await post({ summary: "x", end: { dateTime: "2026-01-07T10:00:00Z" } });
    expect(noStart.status).toBe(400);
    expect(await noStart.json()).toEqual(googleError(400, "required", "Missing start time."));

    const noEnd = await post({ summary: "x", start: { dateTime: "2026-01-07T10:00:00Z" } });
    expect(await noEnd.json()).toEqual(googleError(400, "required", "Missing end time."));

    const backwards = await post(timed("x", "2026-01-07T10:00:00Z", "2026-01-07T09:00:00Z"));
    expect(backwards.status).toBe(400);
    expect(await backwards.json()).toEqual(googleError(400, "timeRangeEmpty", "The specified time range is empty."));

    const noZone = await post(timed("x", "2026-01-07T10:00:00", "2026-01-07T11:00:00"));
    expect(noZone.status).toBe(400);
    expect(await noZone.json()).toEqual(googleError(400, "required", "Missing time zone definition for start time."));

    const mixed = await post({ summary: "x", start: { date: "2026-01-07" }, end: { dateTime: "2026-01-08T00:00:00Z" } });
    expect(mixed.status).toBe(400);

    const garbage = await post(timed("x", "tomorrow", "2026-01-07T11:00:00Z"));
    expect(garbage.status).toBe(400);
    expect(await garbage.json()).toEqual(googleError(400, "invalid", "Invalid start time."));

    const zeroLength = await post(timed("x", "2026-01-07T10:00:00Z", "2026-01-07T10:00:00Z"));
    expect(zeroLength.status).toBe(200);
  });

  it("refuses bad enum values and attendee addresses", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const post = (extra: Record<string, unknown>) =>
      call(fake, a, "POST", "/calendars/primary/events", { body: timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", extra) });
    expect((await post({ colorId: "12" })).status).toBe(400);
    expect((await post({ transparency: "see-through" })).status).toBe(400);
    expect((await post({ visibility: "secret" })).status).toBe(400);
    const badAttendee = await post({ attendees: [{ email: "not-an-address" }] });
    expect(badAttendee.status).toBe(400);
    expect(await badAttendee.json()).toEqual(googleError(400, "invalid", "Invalid attendee email."));
    expect((await post({ attendees: [{ displayName: "No address" }] })).status).toBe(400);
    expect((await post({ extendedProperties: { private: { k: 1 } } })).status).toBe(400);
  });

  it("accepts sendUpdates and refuses an unknown value", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const body = timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z");
    for (const v of ["all", "externalOnly", "none"]) await insert(fake, a, body, "primary", { sendUpdates: v });
    const bad = await call(fake, a, "POST", "/calendars/primary/events", { body, query: { sendUpdates: "everyone" } });
    expect(bad.status).toBe(400);
  });

  it("creates a Meet conference only with conferenceDataVersion=1", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const body = timed("Call", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", {
      conferenceData: { createRequest: { requestId: "req-1", conferenceSolutionKey: { type: "hangoutsMeet" } } },
    });
    const without = await insert(fake, a, body);
    expect(without).not.toHaveProperty("conferenceData");
    expect(without).not.toHaveProperty("hangoutLink");

    const meet = await insert(fake, a, body, "primary", { conferenceDataVersion: "1" });
    expect(meet.hangoutLink).toMatch(/^https:\/\/meet\.google\.com\/[a-z]{3}-[a-z]{4}-[a-z]{3}$/);
    const code = meet.hangoutLink.slice("https://meet.google.com/".length);
    expect(meet.conferenceData).toMatchObject({
      createRequest: { requestId: "req-1", conferenceSolutionKey: { type: "hangoutsMeet" }, status: { statusCode: "success" } },
      entryPoints: [{ entryPointType: "video", uri: meet.hangoutLink, label: `meet.google.com/${code}` }],
      conferenceSolution: { key: { type: "hangoutsMeet" }, name: "Google Meet" },
      conferenceId: code,
    });

    const other = await call(fake, a, "POST", "/calendars/primary/events", {
      body: { ...body, conferenceData: { createRequest: { requestId: "r", conferenceSolutionKey: { type: "addOn" } } } },
      query: { conferenceDataVersion: "1" },
    });
    expect(other.status).toBe(400);
    const badVersion = await call(fake, a, "POST", "/calendars/primary/events", { body, query: { conferenceDataVersion: "2" } });
    expect(badVersion.status).toBe(400);
  });

  it("takes a client-chosen id and refuses a duplicate or malformed one", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const body = timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { id: "chosenid123" });
    expect((await insert(fake, a, body)).id).toBe("chosenid123");
    const dup = await call(fake, a, "POST", "/calendars/primary/events", { body });
    expect(dup.status).toBe(409);
    expect(await dup.json()).toEqual(googleError(409, "duplicate", "The requested identifier already exists."));
    const bad = await call(fake, a, "POST", "/calendars/primary/events", { body: { ...body, id: "UPPER_case!" } });
    expect(bad.status).toBe(400);
  });

  it("gives deterministic ids for the same seed and request sequence", async () => {
    const ids: string[] = [];
    for (let i = 0; i < 2; i++) {
      const fake = await setup();
      const a = await token(fake, ALICE);
      ids.push((await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"))).id);
    }
    expect(ids[0]).toBe(ids[1]);
  });
});

describe("events.get", () => {
  it("returns the event, and Google's 404 for an unknown id", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    expect(await ok(call(fake, a, "GET", `/calendars/primary/events/${ev.id}`))).toEqual(ev);
    expect(await ok(call(fake, a, "GET", `/calendars/${encodeURIComponent(ALICE)}/events/${ev.id}`))).toEqual(ev);
    const missing = await call(fake, a, "GET", "/calendars/primary/events/nosuchevent");
    expect(missing.status).toBe(404);
    expect(await missing.json()).toEqual(googleError(404, "notFound", "Not Found"));
  });
});

describe("events.patch", () => {
  it("changes only the fields given and merges nested objects", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(
      fake,
      a,
      timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", {
        colorId: "5",
        extendedProperties: { private: { keep: "1", drop: "2" }, shared: { s: "3" } },
      }),
    );
    await advance(fake, 60_000);
    const patched = await ok(
      call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, {
        body: { colorId: "11", extendedProperties: { private: { drop: null, added: "4" } } },
      }),
    );
    expect(patched).toMatchObject({
      id: ev.id,
      summary: "x",
      colorId: "11",
      extendedProperties: { private: { keep: "1", added: "4" }, shared: { s: "3" } },
      sequence: 0,
      created: ev.created,
      updated: "2026-01-06T10:01:00.000Z",
    });
    expect(patched.extendedProperties.private).not.toHaveProperty("drop");
    expect(patched.etag).not.toBe(ev.etag);
  });

  it("moves an event, bumping its sequence", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const moved = await ok(
      call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, {
        body: { start: { dateTime: "2026-01-08T09:00:00Z" }, end: { dateTime: "2026-01-08T10:00:00Z" } },
        query: { sendUpdates: "none" },
      }),
    );
    expect(moved.start).toEqual({ dateTime: "2026-01-08T09:00:00Z" });
    expect(moved.sequence).toBe(1);
  });

  it("removes a top-level field patched to null and replaces arrays", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(
      fake,
      a,
      timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { colorId: "5", attendees: [{ email: "c@example.test" }, { email: "d@example.test" }] }),
    );
    const patched = await ok(
      call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { colorId: null, attendees: [{ email: "d@example.test", responseStatus: "accepted" }] } }),
    );
    expect(patched).not.toHaveProperty("colorId");
    expect(patched.attendees).toEqual([{ email: "d@example.test", responseStatus: "accepted" }]);
  });

  it("ignores read-only fields sent back from a read, and refuses an id change", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { attendees: [{ email: ALICE }] }));
    const echoed = await call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { ...ev, summary: "renamed" } });
    expect(echoed.status).toBe(200);
    expect(((await echoed.json()) as { summary: string }).summary).toBe("renamed");
    const other = await call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { id: "someotherid" } });
    expect(other.status).toBe(400);
  });

  it("is a 404 for an unknown event and validates the merged result", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    expect((await call(fake, a, "PATCH", "/calendars/primary/events/nosuchevent", { body: { summary: "x" } })).status).toBe(404);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const backwards = await call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { end: { dateTime: "2026-01-07T08:00:00Z" } } });
    expect(backwards.status).toBe(400);
    expect((await ok(call(fake, a, "GET", `/calendars/primary/events/${ev.id}`))).end).toEqual({ dateTime: "2026-01-07T10:00:00Z" });
  });
});

describe("events.update", () => {
  it("replaces the whole resource", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z", { colorId: "5", description: "d" }));
    const put = await ok(
      call(fake, a, "PUT", `/calendars/primary/events/${ev.id}`, { body: timed("y", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z") }),
    );
    expect(put.summary).toBe("y");
    expect(put).not.toHaveProperty("colorId");
    expect(put).not.toHaveProperty("description");
    const noTimes = await call(fake, a, "PUT", `/calendars/primary/events/${ev.id}`, { body: { summary: "z" } });
    expect(noTimes.status).toBe(400);
  });
});

describe("events.delete", () => {
  it("answers 204, then 410 on a second delete; the event stays readable as cancelled", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const ev = await insert(fake, a, timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const del = await call(fake, a, "DELETE", `/calendars/primary/events/${ev.id}`, { query: { sendUpdates: "all" } });
    expect(del.status).toBe(204);
    expect(await del.text()).toBe("");

    const again = await call(fake, a, "DELETE", `/calendars/primary/events/${ev.id}`);
    expect(again.status).toBe(410);
    expect(await again.json()).toEqual(googleError(410, "deleted", "Resource has been deleted"));

    const got = await ok(call(fake, a, "GET", `/calendars/primary/events/${ev.id}`));
    expect(got).toMatchObject({ id: ev.id, status: "cancelled" });

    expect((await call(fake, a, "PATCH", `/calendars/primary/events/${ev.id}`, { body: { summary: "z" } })).status).toBe(410);
    expect((await call(fake, a, "DELETE", "/calendars/primary/events/nosuchevent")).status).toBe(404);
  });
});

describe("seeded events", () => {
  it("are readable like inserted ones", async () => {
    const fake = await setup({
      googleCalendar: {
        events: [{ calendar: ALICE, id: "seededevent1", ...timed("Seeded", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z") }],
      },
    });
    const a = await token(fake, ALICE);
    expect(await ok(call(fake, a, "GET", "/calendars/primary/events/seededevent1"))).toMatchObject({
      summary: "Seeded",
      organizer: { email: ALICE, self: true },
    });
  });

  it("rolls the whole seed back on a bad event", async () => {
    const fake = await setup();
    const res = await call(fake, null, "GET", "/calendars/primary/events");
    expect(res.status).toBe(401);
    const bad = await fake.handle(
      new Request("http://127.0.0.1/__fake/seed", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({
          googleCalendar: {
            events: [
              { calendar: ALICE, id: "goodevent1", ...timed("ok", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z") },
              { calendar: ALICE, summary: "no times" },
            ],
          },
        }),
      }),
      { allowControl: true },
    );
    expect(bad.status).toBe(400);
    const a = await token(fake, ALICE);
    expect((await call(fake, a, "GET", "/calendars/primary/events/goodevent1")).status).toBe(404);
  });

  it("refuses an unknown account or an unknown field", async () => {
    const fake = await setup();
    await expect(seed(fake, { googleCalendar: { events: [{ calendar: "nobody@example.test", ...timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z") }] } })).rejects.toThrow(/400/);
    await expect(seed(fake, { googleCalendar: { calendars: [{ account: ALICE, colour: "red" }] } })).rejects.toThrow();
    await expect(seed(fake, { googleCalendar: { calendars: [{ account: ALICE, timeZone: "Mars/Olympus" }] } })).rejects.toThrow(/400/);
  });
});
