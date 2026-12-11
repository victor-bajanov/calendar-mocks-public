/**
 * Google's 403 for a token without an acceptable scope carries an ErrorInfo
 * whose metadata names the API service and the RPC method of the call.
 */
import { describe, expect, it } from "vitest";
import { ALICE, SCOPES, call, setup, timed, token } from "../calendar/helpers.ts";
import { auth, BASE as GMAIL, setup as gmailSetup, token as gmailToken, GMAIL_SETTINGS } from "../gmail/helpers.ts";
import { googleApiMethod } from "../../../src/google/oauth/wire.ts";

async function metadataOf(res: Response): Promise<unknown> {
  expect(res.status).toBe(403);
  const body = (await res.json()) as { error: { details: { metadata?: unknown }[] } };
  return body.error.details[0]!.metadata;
}

describe("the 403 ErrorInfo metadata", () => {
  it("names the Calendar service and method", async () => {
    const fake = await setup();
    const t = await token(fake, ALICE, [SCOPES.gmailSend]);
    expect(await metadataOf(await call(fake, t, "GET", "/calendars/primary/events"))).toEqual({
      service: "calendar-json.googleapis.com",
      method: "calendar.v3.Events.List",
    });
    const ro = await token(fake, ALICE, [SCOPES.readonly]);
    const write = await call(fake, ro, "POST", "/calendars/primary/events", { body: timed("x", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z") });
    expect(await metadataOf(write)).toEqual({ service: "calendar-json.googleapis.com", method: "calendar.v3.Events.Insert" });
  });

  it("names the Gmail service and method", async () => {
    const { fake } = await gmailSetup();
    const t = await gmailToken(fake, "ann@example.test", [GMAIL_SETTINGS]);
    const res = await fake.fetch(`${GMAIL}/messages/send`, auth(t, { method: "POST", headers: { "content-type": "application/json" }, body: "{}" }));
    expect(await metadataOf(res)).toEqual({ service: "gmail.googleapis.com", method: "caribou.api.proto.MailboxService.SendMessage" });
  });

  it.each([
    ["GET", "https://www.googleapis.com/calendar/v3/calendars/primary/events", "calendar.v3.Events.List"],
    ["POST", "https://www.googleapis.com/calendar/v3/calendars/a%40example.test/events", "calendar.v3.Events.Insert"],
    ["POST", "https://www.googleapis.com/calendar/v3/calendars/primary/events/watch", "calendar.v3.Events.Watch"],
    ["GET", "https://www.googleapis.com/calendar/v3/calendars/primary/events/e1", "calendar.v3.Events.Get"],
    ["PATCH", "https://www.googleapis.com/calendar/v3/calendars/primary/events/e1", "calendar.v3.Events.Patch"],
    ["PUT", "https://www.googleapis.com/calendar/v3/calendars/primary/events/e1", "calendar.v3.Events.Update"],
    ["DELETE", "https://www.googleapis.com/calendar/v3/calendars/primary/events/e1", "calendar.v3.Events.Delete"],
    ["POST", "https://www.googleapis.com/calendar/v3/freeBusy", "calendar.v3.Freebusy.Query"],
    ["GET", "https://www.googleapis.com/calendar/v3/users/me/calendarList", "calendar.v3.CalendarList.List"],
    ["POST", "https://www.googleapis.com/calendar/v3/users/me/calendarList", "calendar.v3.CalendarList.Insert"],
    ["GET", "https://www.googleapis.com/calendar/v3/users/me/calendarList/c1", "calendar.v3.CalendarList.Get"],
    ["DELETE", "https://www.googleapis.com/calendar/v3/users/me/calendarList/c1", "calendar.v3.CalendarList.Delete"],
    ["GET", "https://www.googleapis.com/calendar/v3/calendars/primary/acl", "calendar.v3.Acl.List"],
    ["POST", "https://www.googleapis.com/calendar/v3/calendars/primary/acl", "calendar.v3.Acl.Insert"],
    ["GET", "https://www.googleapis.com/calendar/v3/calendars/primary/acl/user:b", "calendar.v3.Acl.Get"],
    ["PATCH", "https://www.googleapis.com/calendar/v3/calendars/primary/acl/user:b", "calendar.v3.Acl.Patch"],
    ["PUT", "https://www.googleapis.com/calendar/v3/calendars/primary/acl/user:b", "calendar.v3.Acl.Update"],
    ["DELETE", "https://www.googleapis.com/calendar/v3/calendars/primary/acl/user:b", "calendar.v3.Acl.Delete"],
    ["POST", "https://www.googleapis.com/calendar/v3/channels/stop", "calendar.v3.Channels.Stop"],
    ["POST", "https://gmail.googleapis.com/gmail/v1/users/me/messages/send", "caribou.api.proto.MailboxService.SendMessage"],
    ["GET", "https://gmail.googleapis.com/gmail/v1/users/me/messages", "caribou.api.proto.MailboxService.ListMessages"],
    ["GET", "https://www.googleapis.com/gmail/v1/users/me/messages/m1", "caribou.api.proto.MailboxService.GetMessage"],
    ["GET", "https://www.googleapis.com/calendar/v3/probe", undefined],
  ])("maps %s %s", (method, url, want) => {
    expect(googleApiMethod(new Request(url, { method })).method).toBe(want);
  });
});
