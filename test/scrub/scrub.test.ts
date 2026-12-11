import { describe, expect, it } from "vitest";
import {
  parseExchange,
  scrubCaptureSet,
  type Exchange,
} from "../../src/scrub/index.ts";
import {
  ACCESS,
  ALICE,
  BOB,
  CHANGE_KEY,
  DELTA,
  PAGE,
  SYNC,
  CLIENT_ID,
  GEVT,
  GEVT_2,
  GMSG,
  GRAPH_CAL,
  GRAPH_EVENT,
  GROUP_CAL,
  GSUB,
  OBJECT,
  REFRESH,
  ROOM,
  SECRET,
  TAG,
  TENANT,
  XPROP,
  addr,
  jwt,
} from "./fixtures.ts";

const GCAL = "https://www.googleapis.com/calendar/v3";
const GRAPH = "https://graph.microsoft.com/v1.0";

function ex(
  method: string,
  url: string,
  resBody: unknown,
  opts: {
    reqHeaders?: Record<string, string | string[]>;
    resHeaders?: Record<string, string | string[]>;
    reqBody?: unknown;
    reqContentType?: string;
    status?: number;
  } = {},
): Exchange {
  const reqText =
    opts.reqBody === undefined
      ? null
      : typeof opts.reqBody === "string"
        ? opts.reqBody
        : JSON.stringify(opts.reqBody);
  return parseExchange({
    format: "calendar-mocks/exchange/v1",
    request: {
      method,
      url,
      headers: {
        ...(reqText !== null
          ? { "content-type": opts.reqContentType ?? "application/json" }
          : {}),
        ...opts.reqHeaders,
      },
      body: reqText === null ? null : { text: reqText },
    },
    response: {
      status: opts.status ?? 200,
      headers: { "content-type": "application/json; charset=UTF-8", ...opts.resHeaders },
      body: resBody === null ? null : { text: JSON.stringify(resBody) },
    },
  });
}

/** Everything the scrubbed set would write, as one string. */
function dump(set: ReturnType<typeof scrubCaptureSet>): string {
  return JSON.stringify(set);
}

function resJson(set: ReturnType<typeof scrubCaptureSet>, i: number): any {
  const body = set[i]!.exchange.response.body;
  if (body === null || !("json" in body)) throw new Error("expected a json body");
  return body.json;
}

function reqJson(set: ReturnType<typeof scrubCaptureSet>, i: number): any {
  const body = set[i]!.exchange.request.body;
  if (body === null || !("json" in body)) throw new Error("expected a json body");
  return body.json;
}

const googleEvent = {
  kind: "calendar#event",
  etag: '"3181161784712000"',
  id: GEVT,
  status: "confirmed",
  htmlLink:
    "https://www.google.com/calendar/event?eid=" +
    Buffer.from(`${GEVT} ${ALICE}`).toString("base64").replace(/=+$/, ""),
  summary: `${TAG} Quarterly review with Bob`,
  description: "Dial in at acme-corp.de/bridge",
  location: "Level 3, 12 Example St",
  creator: { email: ALICE, self: true },
  organizer: { email: ALICE, displayName: "Alice Anders", self: true },
  attendees: [
    { email: BOB, displayName: "Bob Brown", responseStatus: "accepted" },
    { email: ROOM, resource: true, responseStatus: "accepted" },
  ],
  start: { dateTime: "2026-11-18T09:00:00+11:00", timeZone: "Australia/Sydney" },
  end: { dateTime: "2026-11-18T10:00:00+11:00", timeZone: "Australia/Sydney" },
  iCalUID: addr(GEVT, "google.com"),
  recurringEventId: GEVT_2,
  extendedProperties: { private: { [XPROP]: "c-42" } },
  colorId: "11",
};

describe("capture format", () => {
  it("accepts a well-formed exchange and a plain-string body shorthand", () => {
    const e = parseExchange({
      format: "calendar-mocks/exchange/v1",
      request: { method: "GET", url: `${GCAL}/users/me/calendarList`, headers: {}, body: null },
      response: { status: 200, headers: {}, body: "hello" },
    });
    expect(e.response.body).toEqual({ text: "hello" });
  });

  it.each([
    [{}, /format/],
    [{ format: "calendar-mocks/exchange/v2" }, /format/],
    [{ format: "calendar-mocks/exchange/v1", request: { method: "GET" } }, /request\.url/],
    [
      {
        format: "calendar-mocks/exchange/v1",
        request: { method: "GET", url: "https://x.test/", headers: {}, body: null },
        response: { status: "200", headers: {}, body: null },
      },
      /response\.status/,
    ],
    [
      {
        format: "calendar-mocks/exchange/v1",
        request: { method: "GET", url: "https://x.test/", headers: { a: 1 }, body: null },
        response: { status: 200, headers: {}, body: null },
      },
      /request\.headers/,
    ],
  ])("rejects a malformed exchange %#", (raw, err) => {
    expect(() => parseExchange(raw)).toThrow(err);
  });
});

describe("addresses", () => {
  it("maps each address to one userN placeholder everywhere in the set", () => {
    const set = scrubCaptureSet([
      ex("GET", `${GCAL}/calendars/${encodeURIComponent(ALICE)}/events`, { items: [googleEvent] }),
      ex("GET", `${GCAL}/calendars/${encodeURIComponent(BOB)}/events`, {
        summary: BOB,
        items: [],
      }),
    ]);
    const out = dump(set);
    expect(out).not.toContain("acme-corp");
    expect(set[0]!.exchange.request.url).toBe(
      `${GCAL}/calendars/user-0001%40calendar-mocks.test/events`,
    );
    const ev = resJson(set, 0).items[0];
    expect(ev.organizer.email).toBe("user-0001@calendar-mocks.test");
    expect(ev.attendees[0].email).toBe("user-0002@calendar-mocks.test");
    expect(set[1]!.exchange.request.url).toBe(
      `${GCAL}/calendars/user-0002%40calendar-mocks.test/events`,
    );
  });

  it("gives resource and group calendars their own placeholder classes", () => {
    const set = scrubCaptureSet([
      ex("GET", `${GCAL}/calendars/${encodeURIComponent(GROUP_CAL)}/events`, { items: [googleEvent] }),
    ]);
    expect(set[0]!.exchange.request.url).toContain("cal-0001%40group.calendar-mocks.test");
    expect(resJson(set, 0).items[0].attendees[1].email).toBe(
      "room-0001@resource.calendar-mocks.test",
    );
  });

  it("decodes double-encoded addresses before mapping them", () => {
    const twice = encodeURIComponent(encodeURIComponent(ALICE));
    const set = scrubCaptureSet([
      ex("GET", `${GCAL}/calendars/${encodeURIComponent(ALICE)}/events?state=${twice}`, {}),
    ]);
    expect(dump(set)).not.toContain("acme-corp");
  });
});

describe("credentials", () => {
  it("replaces the bearer token, drops cookies, and keeps the same token's placeholder", () => {
    const h = { authorization: `Bearer ${ACCESS}`, cookie: "SID=abc" };
    const set = scrubCaptureSet([
      ex("GET", `${GCAL}/users/me/calendarList`, {}, { reqHeaders: h, resHeaders: { "set-cookie": "x=1" } }),
      ex("GET", `${GCAL}/users/me/settings`, {}, { reqHeaders: h }),
    ]);
    expect(set[0]!.exchange.request.headers.authorization).toBe("Bearer tok-access-0001");
    expect(set[1]!.exchange.request.headers.authorization).toBe("Bearer tok-access-0001");
    expect(set[0]!.exchange.request.headers).not.toHaveProperty("cookie");
    expect(set[0]!.exchange.response.headers).not.toHaveProperty("set-cookie");
  });

  it("scrubs a token exchange: form request and JSON response", () => {
    const form = new URLSearchParams({
      grant_type: "refresh_token",
      refresh_token: REFRESH,
      client_id: CLIENT_ID,
      client_secret: SECRET,
    }).toString();
    const set = scrubCaptureSet([
      ex(
        "POST",
        "https://oauth2.googleapis.com/token",
        {
          access_token: ACCESS,
          refresh_token: REFRESH,
          id_token: jwt(ALICE),
          expires_in: 3599,
          scope: "openid https://www.googleapis.com/auth/calendar",
          token_type: "Bearer",
        },
        { reqBody: form, reqContentType: "application/x-www-form-urlencoded" },
      ),
    ]);
    const req = set[0]!.exchange.request.body;
    expect(req).toEqual({
      form: {
        grant_type: "refresh_token",
        refresh_token: "tok-refresh-0001",
        client_id: "client-0001",
        client_secret: "tok-secret-0001",
      },
    });
    const res = resJson(set, 0);
    expect(res.access_token).toBe("tok-access-0001");
    expect(res.refresh_token).toBe("tok-refresh-0001");
    expect(res.id_token).toBe("jwt-0001");
    expect(res.scope).toBe("openid https://www.googleapis.com/auth/calendar");
    expect(res.expires_in).toBe(3599);
  });

  it("catches credential and JWT shapes under any key", () => {
    const set = scrubCaptureSet([
      ex("GET", `${GCAL}/x`, { note: `${ACCESS}|${jwt(BOB)}` }),
    ]);
    expect(resJson(set, 0).note).toBe("tok-access-0001|jwt-0001");
  });
});

describe("Google calendar", () => {
  it("scrubs ids, titles, links and extended properties, keeping structure", () => {
    const set = scrubCaptureSet(
      [
        ex("GET", `${GCAL}/calendars/primary/events?syncToken=${SYNC}&maxResults=250`, {
          kind: "calendar#events",
          nextSyncToken: SYNC,
          nextPageToken: PAGE,
          items: [googleEvent],
        }),
        ex("GET", `${GCAL}/calendars/primary/events/${GEVT}`, googleEvent),
        ex("GET", `${GCAL}/calendars/primary/events/${GEVT_2}_20261118T000000Z`, {}),
      ],
      { terms: [XPROP, "acmesmoke"] },
    );
    const out = dump(set);
    for (const real of [GEVT, GEVT_2, "acme", "Bob", "Alice", "Example St", "google.com/calendar"]) {
      expect(out).not.toContain(real);
    }
    const page = resJson(set, 0);
    expect(page.kind).toBe("calendar#events");
    expect(page.nextSyncToken).toBe("gsync-0001");
    expect(page.nextPageToken).toBe("gpage-0001");
    expect(set[0]!.exchange.request.url).toBe(
      `${GCAL}/calendars/primary/events?syncToken=gsync-0001&maxResults=250`,
    );
    const ev = page.items[0];
    expect(ev.id).toBe("gevt-0001");
    expect(ev.etag).toBe('"3181161784712000"');
    expect(ev.iCalUID).toBe("gevt-0001@calendar-mocks.test");
    expect(ev.recurringEventId).toBe("gevt-0002");
    expect(ev.summary).toBe("Event 0001");
    expect(ev.description).toBe("Body 0001");
    expect(ev.location).toBe("Place 0001");
    expect(ev.organizer.displayName).toBe("Name 0001");
    expect(ev.start).toEqual(googleEvent.start);
    expect(ev.colorId).toBe("11");
    expect(ev.status).toBe("confirmed");
    expect(ev.extendedProperties).toEqual({ private: { "xprop-0001": "xval-0001" } });
    const link = new URL(ev.htmlLink);
    expect(link.hostname).toMatch(/^host-\d{4}\.calendar-mocks\.test$/);
    expect(Buffer.from(link.searchParams.get("eid")!, "base64").toString()).toBe(
      "gevt-0001 user-0001@calendar-mocks.test",
    );
    // The same event id, in a path and a later body, maps to the same placeholder.
    expect(set[1]!.exchange.request.url).toBe(`${GCAL}/calendars/primary/events/gevt-0001`);
    expect(resJson(set, 1).id).toBe("gevt-0001");
    // Instances keep Google's suffix.
    expect(set[2]!.exchange.request.url).toBe(
      `${GCAL}/calendars/primary/events/gevt-0002_20261118T000000Z`,
    );
  });

  it("scrubs extended-property queries and consumer terms anywhere", () => {
    const set = scrubCaptureSet(
      [
        ex(
          "GET",
          `${GCAL}/calendars/primary/events?privateExtendedProperty=${encodeURIComponent(`${XPROP}=c-42`)}`,
          { items: [], note: `see ${XPROP}` },
        ),
      ],
      { terms: [XPROP] },
    );
    expect(set[0]!.exchange.request.url).toBe(
      `${GCAL}/calendars/primary/events?privateExtendedProperty=xprop-0001%3Dxval-0001`,
    );
    expect(dump(set)).not.toMatch(/acme/i);
  });

  it("maps a 21-digit subject and keeps the provider's own endpoint hosts", () => {
    const set = scrubCaptureSet([
      ex("GET", "https://openidconnect.googleapis.com/v1/userinfo", {
        sub: GSUB,
        id: GSUB,
        email: ALICE,
        hd: "acme-corp.de",
        picture: "https://lh3.googleusercontent.com/a/abc",
        iss: "https://accounts.google.com",
      }),
    ]);
    const res = resJson(set, 0);
    expect(res.sub).toBe("gsub-0001");
    expect(res.id).toBe("gsub-0001");
    expect(res.hd).toMatch(/^host-\d{4}\.calendar-mocks\.test$/);
    expect(new URL(res.picture).hostname).toMatch(/\.calendar-mocks\.test$/);
    expect(res.iss).toBe("https://accounts.google.com");
    expect(set[0]!.exchange.request.url).toBe("https://openidconnect.googleapis.com/v1/userinfo");
  });

  it("scrubs Gmail ids and a raw MIME message", () => {
    const mime = [
      `From: ${ALICE}`,
      `To: ${BOB}`,
      "Subject: Your report for the week",
      "Content-Type: text/plain",
      "",
      "Hi Bob, see acme-corp.de",
    ].join("\r\n");
    const set = scrubCaptureSet([
      ex(
        "POST",
        "https://gmail.googleapis.com/gmail/v1/users/me/messages/send",
        { id: GMSG, threadId: GMSG, labelIds: ["SENT"] },
        { reqBody: { raw: Buffer.from(mime).toString("base64url") } },
      ),
    ]);
    const res = resJson(set, 0);
    expect(res.id).toBe("gmsg-0001");
    expect(res.threadId).toBe("gmsg-0001");
    expect(res.labelIds).toEqual(["SENT"]);
    const raw = Buffer.from(reqJson(set, 0).raw, "base64url").toString();
    expect(raw).toBe(
      [
        "From: user-0001@calendar-mocks.test",
        "To: user-0002@calendar-mocks.test",
        "Subject: Subject 0001",
        "Content-Type: text/plain",
        "",
        "Body 0001",
      ].join("\r\n"),
    );
  });
});

describe("Microsoft Graph", () => {
  it("scrubs Graph ids, GUIDs, etags, links and delta tokens", () => {
    const graphEvent = {
      "@odata.etag": `W/"${CHANGE_KEY}"`,
      id: GRAPH_EVENT,
      changeKey: CHANGE_KEY,
      subject: `${TAG} Planning`,
      bodyPreview: "Agenda attached",
      body: { contentType: "html", content: "<p>Agenda</p>" },
      iCalUId: "040000008200E00074C5B7101A82E00800000000D0E8F1E2A3B4C5D6",
      webLink: `https://outlook.office365.com/owa/?itemid=${encodeURIComponent(GRAPH_EVENT)}&exvsurl=1`,
      organizer: { emailAddress: { name: "Alice Anders", address: ALICE } },
      onlineMeeting: { joinUrl: "https://teams.microsoft.com/l/meetup-join/19%3ameeting_x" },
      singleValueExtendedProperties: [
        { id: `String {${OBJECT}} Name ${XPROP}`, value: "c-42" },
      ],
      start: { dateTime: "2026-11-18T09:00:00.0000000", timeZone: "UTC" },
    };
    const set = scrubCaptureSet(
      [
        ex("GET", `${GRAPH}/users/${encodeURIComponent(ALICE)}/calendars/${GRAPH_CAL}/events`, {
          "@odata.context": `${GRAPH}/$metadata#users('${encodeURIComponent(ALICE)}')/events`,
          value: [graphEvent],
          "@odata.deltaLink": `${GRAPH}/me/calendarView/delta?$deltatoken=${DELTA}`,
        }),
        ex("GET", `${GRAPH}/me/events/${GRAPH_EVENT}`, graphEvent, {
          resHeaders: { "request-id": TENANT, etag: `W/"${CHANGE_KEY}"` },
        }),
        ex("GET", "https://graph.microsoft.com/oidc/userinfo", { tid: TENANT, oid: OBJECT, sub: "Zr1bKq2lBqA6", name: "Alice Anders" }),
      ],
      { terms: [XPROP] },
    );
    const out = dump(set);
    for (const real of [GRAPH_EVENT, GRAPH_CAL, TENANT, OBJECT, "acme", "Alice", "office365", "teams.microsoft", "040000008200"]) {
      expect(out).not.toContain(real);
    }
    expect(set[0]!.exchange.request.url).toBe(
      `${GRAPH}/users/user-0001%40calendar-mocks.test/calendars/graph-calendar-0001/events`,
    );
    const page = resJson(set, 0);
    expect(page["@odata.context"]).toBe(
      `${GRAPH}/$metadata#users('user-0001%40calendar-mocks.test')/events`,
    );
    expect(page["@odata.deltaLink"]).toBe(`${GRAPH}/me/calendarView/delta?$deltatoken=graph-delta-0001`);
    const ev = page.value[0];
    expect(ev.id).toBe("graph-event-0001");
    expect(ev["@odata.etag"]).toBe('W/"graph-etag-0001"');
    expect(ev.changeKey).toBe("graph-etag-0001");
    expect(ev.subject).toBe("Subject 0001");
    expect(ev.bodyPreview).toBe("Body 0001");
    expect(ev.body).toEqual({ contentType: "html", content: "Body 0002" });
    expect(ev.iCalUId).toBe("ical-0001");
    expect(ev.organizer.emailAddress).toEqual({
      name: "Name 0001",
      address: "user-0001@calendar-mocks.test",
    });
    expect(ev.singleValueExtendedProperties[0]).toEqual({
      id: "String {00000000-0000-0000-0000-000000000001} Name xprop-0001",
      value: "xval-0001",
    });
    expect(ev.start).toEqual({ dateTime: "2026-11-18T09:00:00.0000000", timeZone: "UTC" });
    expect(set[1]!.exchange.request.url).toBe(`${GRAPH}/me/events/graph-event-0001`);
    expect(set[1]!.exchange.response.headers["request-id"]).toBe("00000000-0000-0000-0000-000000000002");
    expect(set[1]!.exchange.response.headers.etag).toBe('W/"graph-etag-0001"');
    const who = resJson(set, 2);
    expect(who.tid).toBe("00000000-0000-0000-0000-000000000002");
    expect(who.oid).toBe("00000000-0000-0000-0000-000000000001");
    expect(who.sub).toBe("sub-0001");
    expect(who.name).toBe("Name 0001");
  });
});

describe("the set", () => {
  it("is deterministic: the same input gives byte-identical output", () => {
    const input = () => [
      ex("GET", `${GCAL}/calendars/primary/events`, { items: [googleEvent] }),
      ex("GET", `${GRAPH}/me/events/${GRAPH_EVENT}`, { id: GRAPH_EVENT }),
    ];
    expect(dump(scrubCaptureSet(input(), { terms: [XPROP] }))).toBe(
      dump(scrubCaptureSet(input(), { terms: [XPROP] })),
    );
  });

  it("names each exchange by provider and endpoint, with ids folded", () => {
    const set = scrubCaptureSet([
      ex("GET", `${GCAL}/calendars/${encodeURIComponent(ALICE)}/events/${GEVT}`, {}),
      ex("PATCH", `${GRAPH}/me/events/${GRAPH_EVENT}`, {}),
      ex("POST", "https://oauth2.googleapis.com/token", {}),
      ex("GET", "https://api.acme-corp.de/v2/things", {}),
    ]);
    expect(set.map((s) => [s.provider, s.endpoint])).toEqual([
      ["google", "get_calendar_v3_calendars_id_events_id"],
      ["microsoft", "patch_v1-0_me_events_id"],
      ["google", "post_token"],
      ["other", "get_v2_things"],
    ]);
  });

  it("keeps a non-JSON text body as text, scrubbed", () => {
    const e = parseExchange({
      format: "calendar-mocks/exchange/v1",
      request: { method: "GET", url: `${GCAL}/x`, headers: {}, body: null },
      response: {
        status: 404,
        headers: { "content-type": "text/plain" },
        body: { text: `no calendar ${ALICE}` },
      },
    });
    const set = scrubCaptureSet([e]);
    expect(set[0]!.exchange.response.body).toEqual({
      text: "no calendar user-0001@calendar-mocks.test",
    });
    expect(set[0]!.exchange.response.status).toBe(404);
  });

  it("rejects a term that would break the JSON it is replaced in", () => {
    expect(() => scrubCaptureSet([], { terms: ['a"b'] })).toThrow(/term/);
    expect(() => scrubCaptureSet([], { terms: ["ab"] })).toThrow(/term/);
  });
});

describe("review fixes (leaks found in review)", () => {
  function raw(
    method: string,
    url: string,
    req: { headers?: Record<string, string>; text?: string },
    res: { headers?: Record<string, string>; text?: string; status?: number },
  ): Exchange {
    return parseExchange({
      format: "calendar-mocks/exchange/v1",
      request: { method, url, headers: req.headers ?? {}, body: req.text ?? null },
      response: { status: res.status ?? 200, headers: res.headers ?? {}, body: res.text ?? null },
    });
  }

  it("parses token bodies whatever the content type says", () => {
    const form = new URLSearchParams({ grant_type: "refresh_token", refresh_token: "opaque-refresh-value-1" }).toString();
    const set = scrubCaptureSet([
      raw("POST", "https://oauth2.googleapis.com/token", { text: form }, {
        headers: { "content-type": "text/plain" },
        text: JSON.stringify({ access_token: "opaque-access-value-1", expires_in: 3599 }),
      }),
    ]);
    expect(set[0]!.exchange.request.body).toEqual({
      form: { grant_type: "refresh_token", refresh_token: "tok-refresh-0001" },
    });
    expect(resJson(set, 0)).toEqual({ access_token: "tok-access-0001", expires_in: 3599 });
  });

  it("scrubs push-channel headers in requests and responses", () => {
    const h = {
      "x-goog-channel-token": "opaque-channel-token",
      "x-goog-resource-id": "opaque-resource-id-1",
      "x-goog-channel-id": "opaque-channel-id-1",
      "x-goog-resource-uri": `${GCAL}/calendars/${encodeURIComponent(ALICE)}/events`,
    };
    const set = scrubCaptureSet([
      raw("POST", "https://hooks.calendar-mocks.test/webhook", { headers: h }, { headers: h }),
    ]);
    for (const side of [set[0]!.exchange.request.headers, set[0]!.exchange.response.headers]) {
      expect(side["x-goog-channel-token"]).toBe("tok-channel-token-0001");
      expect(side["x-goog-resource-id"]).toBe("gres-0001");
      expect(side["x-goog-channel-id"]).toBe("gchan-0001");
    }
    expect(dump(set)).not.toContain("opaque");
    expect(dump(set)).not.toContain("acme");
  });

  it("maps display names in address headers to Name placeholders", () => {
    const mime = [`From: "Alice Anders" <${ALICE}>`, `Cc: Bob Brown <${BOB}>`, "", "hi"].join("\r\n");
    const set = scrubCaptureSet([
      ex("POST", "https://gmail.googleapis.com/gmail/v1/users/me/messages/send", {
        payload: { headers: [{ name: "From", value: `Alice Anders <${ALICE}>` }] },
      }, { reqBody: { raw: Buffer.from(mime).toString("base64url") } }),
    ]);
    const decoded = Buffer.from(reqJson(set, 0).raw, "base64url").toString();
    expect(decoded).toContain('From: "Name 0001" <user-0001@calendar-mocks.test>');
    expect(decoded).toContain("Cc: Name 0002 <user-0002@calendar-mocks.test>");
    expect(resJson(set, 0).payload.headers[0].value).toBe("Name 0001 <user-0001@calendar-mocks.test>");
  });

  it("treats unknown text-valued keys as free text, keeping structural values", () => {
    const set = scrubCaptureSet([
      ex("GET", `${GRAPH}/me/events`, {
        error: { code: "ErrorItemNotFound", message: "The item for Bob was not found" },
        categories: ["Project Falcon"],
        summaryOverride: "Bob's diary",
        start: { dateTime: "2026-11-18T09:00:00", timeZone: "AUS Eastern Standard Time" },
        scope: "openid Mail.Send",
      }),
    ]);
    const res = resJson(set, 0);
    expect(res.error).toEqual({ code: "ErrorItemNotFound", message: "Text 0001" });
    expect(res.categories).toEqual(["Text 0002"]);
    expect(res.summaryOverride).toBe("Text 0003");
    expect(res.start.timeZone).toBe("AUS Eastern Standard Time");
    expect(res.scope).toBe("openid Mail.Send");
  });

  it("keeps a JSON `code` but scrubs an OAuth code in query and form", () => {
    const set = scrubCaptureSet([
      ex("GET", "https://hooks.calendar-mocks.test/cb?code=4%2F0AbCdEf&state=xyz12345", { error: { code: "invalidRequest" } }),
      ex("POST", "https://oauth2.googleapis.com/token", {}, {
        reqBody: "grant_type=authorization_code&code=4%2F0AbCdEf",
        reqContentType: "application/x-www-form-urlencoded",
      }),
    ]);
    expect(set[0]!.exchange.request.url).toBe("https://hooks.calendar-mocks.test/cb?code=tok-code-0001&state=tok-state-0001");
    expect(resJson(set, 0).error.code).toBe("invalidRequest");
    expect(set[1]!.exchange.request.body).toEqual({ form: { grant_type: "authorization_code", code: "tok-code-0001" } });
  });

  it("treats a spaced value under an unknown query or form key as free text", () => {
    const set = scrubCaptureSet([
      ex("GET", `https://hooks.calendar-mocks.test/cb?x=Alice%20Smith&y=Bob%20Jones&scope=openid%20email&z=plain`, {}),
      ex("POST", "https://hooks.calendar-mocks.test/form", {}, {
        reqBody: "who=Carol+Diaz&scope=openid+email",
        reqContentType: "application/x-www-form-urlencoded",
      }),
    ]);
    const url = set[0]!.exchange.request.url;
    expect(url).toBe("https://hooks.calendar-mocks.test/cb?x=Text%200001&y=Text%200002&scope=openid%20email&z=plain");
    expect(set[1]!.exchange.request.body).toEqual({ form: { who: "Text 0003", scope: "openid email" } });
  });

  it("keeps a spaced $expand as structure, scrubbing only its literals", () => {
    const expand = "singleValueExtendedProperties($filter=id eq 'String {00000000-0000-0000-0000-00000000d0d0} Name tag')";
    const set = scrubCaptureSet([ex("GET", `${GRAPH}/me/events?$expand=${encodeURIComponent(expand)}`, {})]);
    const url = decodeURIComponent(set[0]!.exchange.request.url);
    expect(url).toMatch(/singleValueExtendedProperties\(\$filter=id eq 'String \{[0-9a-f-]+\} Name xprop-0001'\)$/);
    expect(url).not.toContain("tag");
  });

  it("scrubs text literals in OData query values", () => {
    const filter = "subject eq 'Lunch with Bob' and start/dateTime ge '2026-11-18T00:00:00'";
    const set = scrubCaptureSet([
      ex("GET", `${GRAPH}/me/events?$filter=${encodeURIComponent(filter)}&$search=${encodeURIComponent('"Bob"')}`, {}),
    ]);
    const url = decodeURIComponent(set[0]!.exchange.request.url);
    expect(url).toContain("subject eq 'Text 0001' and start/dateTime ge '2026-11-18T00:00:00'");
    expect(url).not.toContain("Bob");
  });

  it("replaces a spaced OData literal whole, even when it holds a host", () => {
    const filter = "subject eq 'Review with acme-corp.de team' or organizer eq '" + ALICE + "'";
    const set = scrubCaptureSet([ex("GET", `${GRAPH}/me/events?$filter=${encodeURIComponent(filter)}`, {})]);
    expect(decodeURIComponent(set[0]!.exchange.request.url)).toContain(
      "subject eq 'Text 0001' or organizer eq 'user-0001@calendar-mocks.test'",
    );
  });

  it("scrubs Gmail part bodies (base64url, nested)", () => {
    const enc = (s: string) => Buffer.from(s).toString("base64url");
    const set = scrubCaptureSet([
      ex("GET", "https://gmail.googleapis.com/gmail/v1/users/me/messages/abc", {
        payload: {
          mimeType: "multipart/mixed",
          body: { size: 0 },
          parts: [
            { mimeType: "text/plain", body: { size: 9, data: enc(`Hi ${ALICE}`) } },
            { mimeType: "multipart/alternative", parts: [{ mimeType: "text/html", body: { data: enc("<p>secret plan</p>") } }] },
          ],
        },
      }),
    ]);
    const parts = resJson(set, 0).payload.parts;
    expect(Buffer.from(parts[0].body.data, "base64url").toString()).toBe("Body 0001");
    expect(Buffer.from(parts[1].parts[0].body.data, "base64url").toString()).toBe("Body 0002");
    expect(parts[0].mimeType).toBe("text/plain");
  });

  it.each(["calendar", "events", "user-0", "Event", "graph-", "googleapis", "https", "exchange/v1", "summary"])(
    "refuses a term that overlaps the grammar or provider vocabulary: %s",
    (term) => {
      expect(() => scrubCaptureSet([], { terms: [term] })).toThrow(/term/);
    },
  );
});
