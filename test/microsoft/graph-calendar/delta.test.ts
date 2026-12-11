import { describe, expect, it } from "vitest";
import type { Fake } from "../../../src/index.ts";
import { createEvent, eventBody, graph, graphErrorCode, makeFake, prop, tokenFor } from "./helpers.ts";

const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";

async function setup() {
  const fake = await makeFake();
  const token = await tokenFor(fake, "alice@contoso.test");
  return { fake, token };
}

/** Follows a delta round to its deltaLink; returns every item and the link. */
async function round(fake: Fake, token: string, first: string, prefer?: string) {
  const items: any[] = [];
  let url: string | undefined = first;
  let deltaLink: string | undefined;
  let pages = 0;
  while (url) {
    const res = await graph(fake, "GET", url, { token, ...(prefer ? { prefer } : {}) });
    if (res.status !== 200) return { status: res.status, res, items, deltaLink: deltaLink as string, pages };
    items.push(...res.body.value);
    pages++;
    expect(res.body["@odata.nextLink"] !== undefined && res.body["@odata.deltaLink"] !== undefined).toBe(false);
    url = res.body["@odata.nextLink"];
    deltaLink = res.body["@odata.deltaLink"] ?? deltaLink;
  }
  return { status: 200, res: null, items, deltaLink: deltaLink as string, pages };
}

describe("GET /me/calendarView/delta", () => {
  it("serves an initial round over the window, paged, ending in a deltaLink that carries only a token", async () => {
    const { fake, token } = await setup();
    for (let i = 0; i < 3; i++) await createEvent(fake, token, eventBody(`E${i}`, `2026-01-07T0${i}:00:00`, `2026-01-07T0${i}:30:00`));
    await createEvent(fake, token, eventBody("Outside", "2026-02-07T09:00:00", "2026-02-07T10:00:00"));
    const r = await round(fake, token, `/me/calendarView/delta?${WINDOW}`, `${'IdType="ImmutableId", outlook.timezone="UTC"'}, odata.maxpagesize=2`);
    expect(r.status).toBe(200);
    expect(r.pages).toBe(2);
    expect(r.items.map((e) => e.subject)).toEqual(["E0", "E1", "E2"]);
    const link = new URL(r.deltaLink);
    expect(link.origin + link.pathname).toBe("https://graph.microsoft.com/v1.0/me/calendarView/delta");
    expect([...link.searchParams.keys()]).toEqual(["$deltatoken"]);
  });

  it("reports changes since the deltaLink: creates, updates, deletes as @removed, and events that left the window", async () => {
    const { fake, token } = await setup();
    const keep = await createEvent(fake, token, eventBody("Keep", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const edit = await createEvent(fake, token, eventBody("Edit", "2026-01-07T11:00:00", "2026-01-07T12:00:00"));
    const del = await createEvent(fake, token, eventBody("Del", "2026-01-07T13:00:00", "2026-01-07T14:00:00"));
    const away = await createEvent(fake, token, eventBody("Away", "2026-01-07T15:00:00", "2026-01-07T16:00:00"));
    const first = await round(fake, token, `/me/calendarView/delta?${WINDOW}`);
    expect(first.items).toHaveLength(4);

    const empty = await round(fake, token, first.deltaLink);
    expect(empty.items).toEqual([]);
    expect(empty.deltaLink).toEqual(expect.any(String));

    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(edit.id)}`, { token, body: { subject: "Edited" } });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(del.id)}`, { token });
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(away.id)}`, {
      token,
      body: { start: { dateTime: "2026-03-01T09:00:00", timeZone: "UTC" }, end: { dateTime: "2026-03-01T10:00:00", timeZone: "UTC" } },
    });
    const added = await createEvent(fake, token, eventBody("New", "2026-01-08T09:00:00", "2026-01-08T10:00:00"));
    const second = await round(fake, token, empty.deltaLink);
    expect(second.status).toBe(200);
    const byId = new Map(second.items.map((e) => [e.id, e]));
    expect(byId.has(keep.id)).toBe(false);
    expect(byId.get(edit.id)).toMatchObject({ subject: "Edited" });
    expect(byId.get(del.id)).toEqual({ "@odata.type": "#microsoft.graph.event", id: del.id, "@removed": { reason: "deleted" } });
    expect(byId.get(away.id)).toMatchObject({ "@removed": { reason: "deleted" } });
    expect(byId.get(added.id)).toMatchObject({ subject: "New" });
  });

  it("keeps the window of the first call: an event moved into it is reported, one outside it never", async () => {
    const { fake, token } = await setup();
    const later = await createEvent(fake, token, eventBody("Later", "2026-01-20T09:00:00", "2026-01-20T10:00:00"));
    const first = await round(fake, token, `/me/calendarView/delta?${WINDOW}`);
    expect(first.items).toEqual([]);
    await createEvent(fake, token, eventBody("Far", "2026-01-21T09:00:00", "2026-01-21T10:00:00"));
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(later.id)}`, {
      token,
      body: { start: { dateTime: "2026-01-06T09:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-06T10:00:00", timeZone: "UTC" } },
    });
    const second = await round(fake, token, first.deltaLink);
    expect(second.items.map((e) => e.subject)).toEqual(["Later"]);
  });

  it("never reports @removed for an event the client never saw in the window", async () => {
    const { fake, token } = await setup();
    const far = await createEvent(fake, token, eventBody("Far", "2026-02-01T09:00:00", "2026-02-01T10:00:00"));
    const gone = await createEvent(fake, token, eventBody("Gone", "2026-02-02T09:00:00", "2026-02-02T10:00:00"));
    const first = await round(fake, token, `/me/calendarView/delta?${WINDOW}`);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(far.id)}`, { token, body: { subject: "Still far" } });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(gone.id)}`, { token });
    const brief = await createEvent(fake, token, eventBody("Brief", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(brief.id)}`, { token });
    const second = await round(fake, token, first.deltaLink);
    expect(second.items).toEqual([]);
  });

  it("reports @removed for an event created mid-round that a later page listed, once it is deleted", async () => {
    const { fake, token } = await setup();
    const prefer = 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=1';
    await createEvent(fake, token, eventBody("A", "2026-01-06T09:00:00", "2026-01-06T10:00:00"));
    await createEvent(fake, token, eventBody("C", "2026-01-09T09:00:00", "2026-01-09T10:00:00"));
    const page1 = await graph(fake, "GET", `/me/calendarView/delta?${WINDOW}`, { token, prefer });
    expect(page1.body.value.map((e: any) => e.subject)).toEqual(["A"]);
    const mid = await createEvent(fake, token, eventBody("Mid", "2026-01-08T09:00:00", "2026-01-08T10:00:00"));
    const rest = await round(fake, token, page1.body["@odata.nextLink"], prefer);
    expect(rest.items.map((e) => e.subject)).toEqual(["Mid", "C"]);
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(mid.id)}`, { token });
    const next = await round(fake, token, rest.deltaLink, prefer);
    expect(next.items).toEqual([{ "@odata.type": "#microsoft.graph.event", id: mid.id, "@removed": { reason: "deleted" } }]);
  });

  it("reports @removed with the REST id when the caller doesn't ask for immutable ids", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("Del", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const rest = (await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token, prefer: null })).body.id;
    const first = await round(fake, token, `/me/calendarView/delta?${WINDOW}`, 'outlook.timezone="UTC"');
    expect(first.items.map((e) => e.id)).toEqual([rest]);
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    const second = await round(fake, token, first.deltaLink, 'outlook.timezone="UTC"');
    expect(second.items).toEqual([{ "@odata.type": "#microsoft.graph.event", id: rest, "@removed": { reason: "deleted" } }]);
  });

  it("carries the first call's $expand into the round's links", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, eventBody("Tagged", "2026-01-07T09:00:00", "2026-01-07T10:00:00", { singleValueExtendedProperties: [{ id: prop("k"), value: "v" }] }));
    const expand = encodeURIComponent(`singleValueExtendedProperties($filter=id eq '${prop("k")}')`);
    const first = await round(fake, token, `/me/calendarView/delta?${WINDOW}&$expand=${expand}`);
    expect(first.items[0].singleValueExtendedProperties).toEqual([{ id: prop("k"), value: "v" }]);
    const ev = first.items[0];
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, { token, body: { subject: "Again" } });
    const second = await round(fake, token, first.deltaLink);
    expect(second.items[0].singleValueExtendedProperties).toEqual([{ id: prop("k"), value: "v" }]);
  });

  it("answers a token it can't serve with 410, and a token from another mailbox too", async () => {
    const { fake, token } = await setup();
    const first = await round(fake, token, `/me/calendarView/delta?${WINDOW}`);
    const bad = await graph(fake, "GET", "/me/calendarView/delta?$deltatoken=garbage", { token });
    expect(bad.status).toBe(410);
    graphErrorCode(bad);
    const dave = await tokenFor(fake, "dave@contoso.test");
    const foreign = await graph(fake, "GET", first.deltaLink, { token: dave });
    expect(foreign.status).toBe(410);
  });

  it("answers a bad skip token with a 400", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/calendarView/delta?$skiptoken=garbage", { token });
    expect(res.status).toBe(400);
    graphErrorCode(res);
  });

  it("needs a window on the first call", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/calendarView/delta", { token });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ErrorInvalidParameter");
  });

  it("refuses $select (documented unsupported on delta) with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", `/me/calendarView/delta?${WINDOW}&$select=subject`, { token });
    expect(res.status).toBe(501);
  });

  it("links follow the link base", async () => {
    const { fake, token } = await setup();
    const base = "http://127.0.0.1:9801";
    const res = await graph(fake, "GET", `/me/calendarView/delta?${WINDOW}`, { token, linkBase: base });
    expect(res.body["@odata.deltaLink"].startsWith(`${base}/graph.microsoft.com/v1.0/me/calendarView/delta?$deltatoken=`)).toBe(true);
  });
});
