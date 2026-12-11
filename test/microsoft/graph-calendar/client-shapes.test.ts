/**
 * The request shapes typical Graph calendar clients send, end to end: a
 * wide-horizon delta with an extended-property $expand and a page-size
 * Prefer, a plain calendarView with a long $select, single-event reads
 * with $select + $expand, a categories read-merge-write, and an RSVP
 * lookup by iCalUId. Nothing here may come back 501.
 */

import { describe, expect, it } from "vitest";
import { createEvent, eventBody, graph, makeFake, prop, tokenFor } from "./helpers.ts";

const PREFER_PAGED = 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=250';
const SELECT = "id,subject,start,end,showAs,isCancelled,isAllDay,isOrganizer,organizer,attendees,categories,sensitivity,iCalUId";
const EXPAND = `singleValueExtendedProperties($filter=${["a", "b", "c"].map((n) => `id eq '${prop(n)}'`).join(" or ")})`;

describe("client request shapes", () => {
  it("serves them all without a 501", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test");
    const created = await graph(fake, "POST", "/me/events", {
      token,
      prefer: PREFER_PAGED,
      body: {
        subject: "Work block",
        body: { contentType: "text", content: "" },
        start: { dateTime: "2026-01-07T09:00:00.000Z", timeZone: "UTC" },
        end: { dateTime: "2026-01-07T10:00:00.000Z", timeZone: "UTC" },
        transactionId: "00000000-0000-4000-8000-000000000001",
        singleValueExtendedProperties: [{ id: prop("a"), value: "x" }],
      },
    });
    expect(created.status).toBe(201);
    const id = encodeURIComponent(created.body.id);

    const params = new URLSearchParams({ startDateTime: "2025-12-09T10:00:00.000Z", endDateTime: "2027-01-06T10:00:00.000Z" });
    params.set("$expand", EXPAND);
    const delta = await graph(fake, "GET", `/me/calendarView/delta?${params}`, { token, prefer: PREFER_PAGED });
    expect(delta.status).toBe(200);
    expect(delta.body.value[0].singleValueExtendedProperties).toEqual([{ id: prop("a"), value: "x" }]);
    const resumed = await graph(fake, "GET", delta.body["@odata.deltaLink"], { token, prefer: PREFER_PAGED });
    expect(resumed.status).toBe(200);

    const view = new URLSearchParams({ startDateTime: "2026-01-05T00:00:00.000Z", endDateTime: "2026-01-12T00:00:00.000Z" });
    view.set("$select", `${SELECT},lastModifiedDateTime`);
    view.set("$expand", EXPAND);
    const cv = await graph(fake, "GET", `/me/calendarView?${view}`, { token, prefer: PREFER_PAGED });
    expect(cv.status).toBe(200);
    expect(cv.body.value[0]).toHaveProperty("lastModifiedDateTime");
    expect(cv.body.value[0]).not.toHaveProperty("body");

    const harnessView = new URLSearchParams({ startDateTime: "2026-01-05T00:00:00Z", endDateTime: "2026-01-12T00:00:00Z", $expand: EXPAND, $top: "250" });
    expect((await graph(fake, "GET", `/me/calendarView?${harnessView}`, { token })).status).toBe(200);

    const single = new URLSearchParams({ $select: SELECT, $expand: EXPAND });
    expect((await graph(fake, "GET", `/me/events/${id}?${single}`, { token, prefer: PREFER_PAGED })).status).toBe(200);
    expect((await graph(fake, "GET", `/me/events/${id}?$expand=${encodeURIComponent(EXPAND)}`, { token })).status).toBe(200);

    const cats = await graph(fake, "GET", `/me/events/${id}?$select=categories`, { token, prefer: PREFER_PAGED });
    const merged = [...cats.body.categories, "Done marker"];
    const patched = await graph(fake, "PATCH", `/me/events/${id}`, { token, prefer: PREFER_PAGED, body: { categories: merged } });
    expect(patched.body.categories).toEqual(["Done marker"]);
    const moved = await graph(fake, "PATCH", `/me/events/${id}`, {
      token,
      body: { start: { dateTime: "2026-01-08T09:00:00+00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-08T10:00:00+00:00", timeZone: "UTC" } },
    });
    expect(moved.status).toBe(200);

    const byUid = await graph(fake, "GET", `/me/events?${new URLSearchParams({ $filter: `iCalUId eq '${created.body.iCalUId}'` })}`, { token });
    expect(byUid.body.value).toHaveLength(1);

    expect((await graph(fake, "DELETE", `/me/events/${id}`, { token, prefer: PREFER_PAGED })).status).toBe(204);
    const journal = fake.journal.query({ fault: true });
    expect(journal).toEqual([]);
  });

  it("answers a mutable-id client (no Prefer) on the same event", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test");
    const ev = await createEvent(fake, token, eventBody("E", "2026-01-07T09:00:00", "2026-01-07T10:00:00"), "/me");
    const res = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token, prefer: null });
    expect(res.status).toBe(200);
    expect(res.body.start).toEqual({ dateTime: "2026-01-07T09:00:00.0000000", timeZone: "UTC" });
  });
});
