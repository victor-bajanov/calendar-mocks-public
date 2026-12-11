import { describe, expect, it } from "vitest";
import { createEvent, eventBody, graph, graphErrorCode, makeFake, prop, tokenFor } from "./helpers.ts";

const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";

async function setup() {
  const fake = await makeFake();
  const token = await tokenFor(fake, "alice@contoso.test");
  return { fake, token };
}

describe("GET /me/calendarView", () => {
  it("returns the events overlapping the window, ordered by start", async () => {
    const { fake, token } = await setup();
    const inside = await createEvent(fake, token, eventBody("Inside", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const straddle = await createEvent(fake, token, eventBody("Straddle", "2026-01-04T23:00:00", "2026-01-05T01:00:00"));
    await createEvent(fake, token, eventBody("Before", "2026-01-04T09:00:00", "2026-01-05T00:00:00"));
    await createEvent(fake, token, eventBody("After", "2026-01-12T00:00:00", "2026-01-12T01:00:00"));
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token });
    expect(res.status).toBe(200);
    expect(res.body["@odata.context"]).toMatch(/^https:\/\/graph\.microsoft\.com\/v1\.0\/\$metadata#/);
    expect(res.body.value.map((e: any) => e.id)).toEqual([straddle.id, inside.id]);
    expect(res.body).not.toHaveProperty("@odata.nextLink");
  });

  it("interprets window bounds without an offset as UTC, with or without a fraction", async () => {
    const { fake, token } = await setup();
    const ev = await createEvent(fake, token, eventBody("X", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const res = await graph(fake, "GET", "/me/calendarView?startDateTime=2026-01-07T09:30:00.000&endDateTime=2026-01-07T09:45:00", { token });
    expect(res.body.value.map((e: any) => e.id)).toEqual([ev.id]);
    const offset = await graph(fake, "GET", `/me/calendarView?startDateTime=${encodeURIComponent("2026-01-07T20:00:00+11:00")}&endDateTime=${encodeURIComponent("2026-01-07T20:30:00+11:00")}`, { token });
    expect(offset.body.value.map((e: any) => e.id)).toEqual([ev.id]);
  });

  it("needs both window bounds (Graph's 400)", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", "/me/calendarView?startDateTime=2026-01-05T00:00:00Z", { token });
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ErrorInvalidParameter");
  });

  it("pages with $top and an @odata.nextLink that follows the link base", async () => {
    const { fake, token } = await setup();
    for (let i = 0; i < 5; i++) {
      await createEvent(fake, token, eventBody(`E${i}`, `2026-01-07T0${i}:00:00`, `2026-01-07T0${i}:30:00`));
    }
    const base = "http://127.0.0.1:9800";
    const seen: string[] = [];
    let url: string | undefined = `/me/calendarView?${WINDOW}&$top=2&$select=subject`;
    let pages = 0;
    while (url) {
      const res = await graph(fake, "GET", url.startsWith("http") ? url.replace(`${base}/graph.microsoft.com/v1.0`, "https://graph.microsoft.com/v1.0") : url, { token, linkBase: base });
      expect(res.status).toBe(200);
      seen.push(...res.body.value.map((e: any) => e.subject));
      url = res.body["@odata.nextLink"];
      if (url) expect(url.startsWith(`${base}/graph.microsoft.com/v1.0/me/calendarView?`)).toBe(true);
      pages++;
    }
    expect(pages).toBe(3);
    expect(seen).toEqual(["E0", "E1", "E2", "E3", "E4"]);
  });

  it("defaults to pages of 10, and takes the page size from Prefer odata.maxpagesize", async () => {
    const { fake, token } = await setup();
    for (let i = 0; i < 12; i++) {
      await createEvent(fake, token, eventBody(`E${i}`, `2026-01-07T${String(i).padStart(2, "0")}:00:00`, `2026-01-07T${String(i).padStart(2, "0")}:30:00`));
    }
    const def = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token });
    expect(def.body.value).toHaveLength(10);
    expect(def.body["@odata.nextLink"]).toEqual(expect.any(String));
    const big = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token, prefer: 'IdType="ImmutableId", outlook.timezone="UTC", odata.maxpagesize=250' });
    expect(big.body.value).toHaveLength(12);
    expect(big.body).not.toHaveProperty("@odata.nextLink");
  });

  it("applies $select, $orderby and $filter", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, eventBody("A", "2026-01-07T09:00:00", "2026-01-07T10:00:00", { showAs: "free" }));
    await createEvent(fake, token, eventBody("B", "2026-01-08T09:00:00", "2026-01-08T10:00:00"));
    await createEvent(fake, token, eventBody("C", "2026-01-06T09:00:00", "2026-01-06T10:00:00"));
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}&$select=subject,showAs&$orderby=${encodeURIComponent("start/dateTime desc")}&$filter=${encodeURIComponent("showAs eq 'busy'")}`, { token });
    expect(res.status).toBe(200);
    expect(res.body.value.map((e: any) => e.subject)).toEqual(["B", "C"]);
    expect(Object.keys(res.body.value[0]).sort()).toEqual(["@odata.etag", "id", "showAs", "subject"]);
  });

  it("refuses an $orderby it doesn't model with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}&$orderby=importance`, { token });
    expect(res.status).toBe(501);
  });

  it("expands only the named extended properties, and leaves the property out when none match", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, eventBody("Tagged", "2026-01-07T09:00:00", "2026-01-07T10:00:00", { singleValueExtendedProperties: [{ id: prop("k"), value: "v" }, { id: prop("j"), value: "w" }] }));
    await createEvent(fake, token, eventBody("Plain", "2026-01-07T11:00:00", "2026-01-07T12:00:00"));
    const expand = `singleValueExtendedProperties($filter=id eq '${prop("k")}')`;
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}&$expand=${encodeURIComponent(expand)}`, { token });
    expect(res.body.value[0].singleValueExtendedProperties).toEqual([{ id: prop("k"), value: "v" }]);
    expect(res.body.value[1]).not.toHaveProperty("singleValueExtendedProperties");
  });

  it("matches extended property ids case-insensitively", async () => {
    const { fake, token } = await setup();
    await createEvent(fake, token, eventBody("Tagged", "2026-01-07T09:00:00", "2026-01-07T10:00:00", { singleValueExtendedProperties: [{ id: prop("k"), value: "v" }] }));
    const expand = `singleValueExtendedProperties($filter=id eq '${prop("k").toLowerCase()}')`;
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}&$expand=${encodeURIComponent(expand)}`, { token });
    expect(res.body.value[0].singleValueExtendedProperties).toEqual([{ id: prop("k"), value: "v" }]);
  });

  it("refuses an $expand it doesn't model with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}&$expand=attachments`, { token });
    expect(res.status).toBe(501);
  });

  it("refuses a query parameter it doesn't model with a 501", async () => {
    const { fake, token } = await setup();
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}&$count=true`, { token });
    expect(res.status).toBe(501);
  });
});
