import { describe, expect, it } from "vitest";
import { createEvent, eventBody, graph, graphErrorCode, makeFake, PINNED, prop, tokenFor } from "./helpers.ts";

const START = "2026-01-07T09:00:00";
const END = "2026-01-07T10:00:00";

async function setup() {
  const fake = await makeFake();
  const token = await tokenFor(fake, "alice@contoso.test");
  return { fake, token };
}

describe("POST /me/events", () => {
  it("creates an event and answers 201 with Graph's event shape", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "POST", "/me/events", {
      token,
      body: eventBody("Planning", START, END, { body: { contentType: "text", content: "agenda" } }),
    });
    expect(res.status).toBe(201);
    expect(res.headers.get("content-type")).toMatch(/^application\/json/);
    const ev = res.body;
    expect(ev).toMatchObject({
      "@odata.etag": expect.stringMatching(/^W\/".+"$/),
      id: expect.any(String),
      subject: "Planning",
      start: { dateTime: "2026-01-07T09:00:00.0000000", timeZone: "UTC" },
      end: { dateTime: "2026-01-07T10:00:00.0000000", timeZone: "UTC" },
      showAs: "busy",
      sensitivity: "normal",
      isAllDay: false,
      isCancelled: false,
      isOrganizer: true,
      type: "singleInstance",
      seriesMasterId: null,
      categories: [],
      responseStatus: { response: "organizer", time: "0001-01-01T00:00:00Z" },
      organizer: { emailAddress: { name: "Alice Example", address: "alice@contoso.test" } },
      attendees: [],
      iCalUId: expect.stringMatching(/^040000008200E00074C5B7101A82E008[0-9A-F]+$/),
      changeKey: expect.any(String),
    });
    expect(ev.uid).toBe(ev.iCalUId);
    expect(ev.createdDateTime).toBe(new Date(PINNED).toISOString().replace(/\.\d+Z$/, ".0000000Z"));
    expect(ev.lastModifiedDateTime).toBe(ev.createdDateTime);
    expect(ev["@odata.etag"]).toBe(`W/"${ev.changeKey}"`);
    expect(ev.body).toEqual({ contentType: "html", content: expect.stringContaining("agenda") });
    expect(ev.bodyPreview).toBe("agenda");
    // No extended properties requested: none in the body.
    expect(ev).not.toHaveProperty("singleValueExtendedProperties");
  });

  it("accepts ISO instants with a fraction and a Z, as the date-time of a UTC event", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Z form", "2026-01-07T09:00:00.000Z", "2026-01-07T09:30:00.000Z"));
    expect(ev.start).toEqual({ dateTime: "2026-01-07T09:00:00.0000000", timeZone: "UTC" });
    expect(ev.end).toEqual({ dateTime: "2026-01-07T09:30:00.0000000", timeZone: "UTC" });
  });

  it("stores attendees, categories, showAs, sensitivity, location and the online-meeting request", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(
      fake,
      token,
      eventBody("Meet", START, END, {
        attendees: [
          { emailAddress: { address: "dave@contoso.test" }, type: "required" },
          { emailAddress: { address: "ext@example.com", name: "Ext" }, type: "optional" },
        ],
        categories: ["Blue category"],
        showAs: "tentative",
        sensitivity: "private",
        location: { displayName: "Room 1" },
        isOnlineMeeting: true,
        onlineMeetingProvider: "teamsForBusiness",
        transactionId: "tx-1",
      }),
    );
    expect(ev.attendees).toEqual([
      { type: "required", status: { response: "none", time: "0001-01-01T00:00:00Z" }, emailAddress: { name: "dave@contoso.test", address: "dave@contoso.test" } },
      { type: "optional", status: { response: "none", time: "0001-01-01T00:00:00Z" }, emailAddress: { name: "Ext", address: "ext@example.com" } },
    ]);
    expect(ev).toMatchObject({
      categories: ["Blue category"],
      showAs: "tentative",
      sensitivity: "private",
      location: { displayName: "Room 1" },
      isOnlineMeeting: true,
      onlineMeetingProvider: "teamsForBusiness",
      onlineMeeting: { joinUrl: expect.stringMatching(/^https:\/\//) },
      transactionId: "tx-1",
    });
  });

  it("replays a transactionId to the event it already created instead of creating another", async () => {
    const { fake, token } = await setup();
    const a = await createEvent(fake, token, eventBody("Once", START, END, { transactionId: "tx-9" }));
    const b = await createEvent(fake, token, eventBody("Once", START, END, { transactionId: "tx-9" }));
    expect(b.id).toBe(a.id);
    const list = await graph(fake, "GET", "/me/events", { token });
    expect(list.body.value).toHaveLength(1);
  });

  it("writes and reads back singleValueExtendedProperties through $expand", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(
      fake,
      token,
      eventBody("Tagged", START, END, {
        singleValueExtendedProperties: [
          { id: prop("tag"), value: "c-1" },
          { id: prop("other"), value: "o-1" },
        ],
      }),
    );
    const expand = `singleValueExtendedProperties($filter=id eq '${prop("tag")}' or id eq '${prop("missing")}')`;
    const got = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}?$expand=${encodeURIComponent(expand)}`, { token });
    expect(got.status).toBe(200);
    expect(got.body.singleValueExtendedProperties).toEqual([{ id: prop("tag"), value: "c-1" }]);

    const none = `singleValueExtendedProperties($filter=id eq '${prop("missing")}')`;
    const without = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}?$expand=${encodeURIComponent(none)}`, { token });
    expect(without.body).not.toHaveProperty("singleValueExtendedProperties");
  });

  it("refuses a body field it doesn't model with a 501", async () => {
    const { fake, token } = await setup();
    // (Daily and weekly recurrence is modelled: recurrence.test.ts.)
    const res = await graph(fake, "POST", "/me/events", { token, body: eventBody("X", START, END, { responseRequested: false }) });
    expect(res.status).toBe(501);
    expect(res.body).toMatchObject({ error: "fake_unimplemented", kind: "body_field", field: "responseRequested" });
  });

  it("refuses a Windows time zone name with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "POST", "/me/events", {
      token,
      body: { subject: "X", start: { dateTime: START, timeZone: "Pacific Standard Time" }, end: { dateTime: END, timeZone: "UTC" } },
    });
    expect(res.status).toBe(501);
    expect(res.body.what).toMatch(/Pacific Standard Time/);
  });

  it("answers a missing start or an end before the start as a Graph 400", async () => {
    const { fake, token } = await setup();
    const noStart = await graph(fake, "POST", "/me/events", { token, body: { subject: "X", end: { dateTime: END, timeZone: "UTC" } } });
    expect(noStart.status).toBe(400);
    graphErrorCode(noStart);
    const backwards = await graph(fake, "POST", "/me/events", { token, body: eventBody("X", END, START) });
    expect(backwards.status).toBe(400);
    graphErrorCode(backwards);
  });

  it("answers malformed JSON as a Graph 400", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "POST", "/me/events", { token, body: "{not json" });
    expect(res.status).toBe(400);
    graphErrorCode(res);
  });
});

describe("immutable ids (Prefer IdType)", () => {
  it("hands back the immutable id under IdType=ImmutableId and the REST id without it; both address the event", async () => {
    const { fake, token } = await setup();
    const immutable = (await createEvent(fake, token, eventBody("Ids", START, END))).id as string;
    const rest = await graph(fake, "GET", `/me/events/${encodeURIComponent(immutable)}`, { token, prefer: 'outlook.timezone="UTC"' });
    expect(rest.status).toBe(200);
    expect(rest.body.id).not.toBe(immutable);
    const back = await graph(fake, "GET", `/me/events/${encodeURIComponent(rest.body.id)}`, { token });
    expect(back.body.id).toBe(immutable);
    const created = await graph(fake, "POST", "/me/events", { token, prefer: null, body: eventBody("Rest", START, END) });
    expect(created.status).toBe(201);
    const again = await graph(fake, "GET", `/me/events/${encodeURIComponent(created.body.id)}`, { token });
    expect(again.body.id).not.toBe(created.body.id);
  });

  it("refuses a Prefer it doesn't model with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/events", { token, prefer: 'return=minimal' });
    expect(res.status).toBe(501);
    expect(res.body).toMatchObject({ error: "fake_unimplemented", kind: "header" });
    const tz = await graph(fake, "GET", "/me/events", { token, prefer: 'outlook.timezone="Pacific Standard Time"' });
    expect(tz.status).toBe(501);
  });

  it("accepts the worker's Prefer, page size included", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/events", { token, prefer: 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=250' });
    expect(res.status).toBe(200);
  });
});

describe("GET /me/events/{id}", () => {
  it("returns only the selected properties, plus id and the etag", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Sel", START, END, { categories: ["A", "B"] }));
    const res = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}?$select=categories`, { token });
    expect(res.status).toBe(200);
    expect(res.body).toEqual({ "@odata.context": expect.any(String), "@odata.etag": ev["@odata.etag"], id: ev.id, categories: ["A", "B"] });
  });

  it("answers an unknown $select property as a 400", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Sel", START, END));
    const res = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}?$select=nope`, { token });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("RequestBroker--ParseUri");
  });

  it("answers a missing event 404 ErrorItemNotFound and a malformed id 400 ErrorInvalidIdMalformed", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Gone", START, END));
    expect((await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token })).status).toBe(204);
    const gone = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    expect(gone.status).toBe(404);
    expect(graphErrorCode(gone)).toBe("ErrorItemNotFound");
    const bad = await graph(fake, "GET", "/me/events/not-an-id", { token });
    expect(bad.status).toBe(400);
    expect(graphErrorCode(bad)).toBe("ErrorInvalidIdMalformed");
  });

  it("doesn't find another mailbox's event under /me", async () => {
    const { fake, token } = await setup();
    const daveToken = await tokenFor(fake, "dave@contoso.test");
    const ev = await createEvent(fake, daveToken, eventBody("Dave's", START, END));
    const res = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    expect(res.status).toBe(404);
  });
});

describe("PATCH /me/events/{id}", () => {
  it("moves an event, bumps the change key and lastModifiedDateTime, and answers the updated event", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Move", START, END));
    fake.clock.advance(60_000);
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, {
      token,
      body: { start: { dateTime: "2026-01-08T09:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-08T11:00:00", timeZone: "UTC" } },
    });
    expect(res.status).toBe(200);
    expect(res.body.start.dateTime).toBe("2026-01-08T09:00:00.0000000");
    expect(res.body.end.dateTime).toBe("2026-01-08T11:00:00.0000000");
    expect(res.body.changeKey).not.toBe(ev.changeKey);
    expect(Date.parse(res.body.lastModifiedDateTime)).toBe(Date.parse(ev.lastModifiedDateTime) + 60_000);
    expect(res.body.createdDateTime).toBe(ev.createdDateTime);
  });

  it("replaces categories, keeps unrelated fields, and upserts extended properties", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(
      fake,
      token,
      eventBody("Cat", START, END, { categories: ["Keep"], singleValueExtendedProperties: [{ id: prop("a"), value: "1" }, { id: prop("b"), value: "2" }] }),
    );
    const id = encodeURIComponent(ev.id);
    await graph(fake, "PATCH", `/me/events/${id}`, { token, body: { categories: ["Keep", "Done"] } });
    await graph(fake, "PATCH", `/me/events/${id}`, { token, body: { singleValueExtendedProperties: [{ id: prop("b"), value: "3" }, { id: prop("c"), value: "4" }] } });
    const expand = `singleValueExtendedProperties($filter=id eq '${prop("a")}' or id eq '${prop("b")}' or id eq '${prop("c")}')`;
    const res = await graph(fake, "GET", `/me/events/${id}?$expand=${encodeURIComponent(expand)}`, { token });
    expect(res.body.subject).toBe("Cat");
    expect(res.body.categories).toEqual(["Keep", "Done"]);
    expect(res.body.singleValueExtendedProperties).toEqual([
      { id: prop("a"), value: "1" },
      { id: prop("b"), value: "3" },
      { id: prop("c"), value: "4" },
    ]);
    const cleared = await graph(fake, "PATCH", `/me/events/${id}`, { token, body: { categories: [] } });
    expect(cleared.body.categories).toEqual([]);
  });

  it("refuses a PATCH that would put the end before the start", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Bad", START, END));
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, { token, body: { start: { dateTime: "2026-01-07T11:00:00", timeZone: "UTC" } } });
    expect(res.status).toBe(400);
    graphErrorCode(res);
  });

  it("refuses changing isOnlineMeeting on PATCH (modelled on create only) with a 501", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Online", START, END));
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, { token, body: { isOnlineMeeting: true } });
    expect(res.status).toBe(501);
    expect(res.body).toMatchObject({ error: "fake_unimplemented" });
  });

  it("answers 404 for a missing event", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Gone", START, END));
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    const res = await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, { token, body: { subject: "x" } });
    expect(res.status).toBe(404);
  });
});

describe("DELETE /me/events/{id}", () => {
  it("answers 204 with no body, then 404 on a second delete", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Del", START, END));
    const first = await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    expect(first).toMatchObject({ status: 204, body: null });
    const second = await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    expect(second.status).toBe(404);
    expect(graphErrorCode(second)).toBe("ErrorItemNotFound");
  });
});

describe("GET /me/events", () => {
  it("finds an event by iCalUId with $filter, escaping quotes", async () => {
    const { fake, token } = await setup();
    const a = await createEvent(fake, token, eventBody("A", START, END));
    await createEvent(fake, token, eventBody("B", START, END));
    const res = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent(`iCalUId eq '${a.iCalUId}'`)}`, { token });
    expect(res.status).toBe(200);
    expect(res.body.value.map((e: any) => e.id)).toEqual([a.id]);
    const none = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent("iCalUId eq 'it''s'")}`, { token });
    expect(none.body.value).toEqual([]);
  });

  it("answers a $filter it doesn't model with a 501 and a malformed one with a 400", async () => {
    const { fake, token } = await setup();
    const unmodelled = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent("contains(subject,'x')")}`, { token });
    expect(unmodelled.status).toBe(501);
    const malformed = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent("subject eq")}`, { token });
    expect(malformed.status).toBe(400);
    graphErrorCode(malformed);
  });

  it("supports and/or, booleans and date-time comparisons in $filter", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, eventBody("Early", "2026-01-07T08:00:00", "2026-01-07T08:30:00", { showAs: "free" }));
    const late = await createEvent(fake, token, eventBody("Late", "2026-01-07T15:00:00", "2026-01-07T16:00:00"));
    const f = "start/dateTime ge '2026-01-07T12:00:00' and isCancelled eq false and (showAs eq 'busy' or showAs eq 'oof')";
    const res = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent(f)}`, { token });
    expect(res.status).toBe(200);
    expect(res.body.value.map((e: any) => e.id)).toEqual([late.id]);
  });
});

describe("errors", () => {
  it("answers no token with Graph's 401", async () => {
    const fake = await makeFake();
    const res = await graph(fake, "GET", "/me/events");
    expect(res.status).toBe(401);
    expect(graphErrorCode(res)).toBe("InvalidAuthenticationToken");
  });

  it("echoes client-request-id in the error's innerError", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/events/not-an-id", { token, headers: { "client-request-id": "abc-123" } });
    expect(res.body.error.innerError["client-request-id"]).toBe("abc-123");
  });

  it("answers an endpoint it doesn't model with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/calendars/x/events", { token });
    expect(res.status).toBe(501);
  });
});
