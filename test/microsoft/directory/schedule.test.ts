import { describe, expect, it } from "vitest";
import { control, createEvent, eventBody, fullToken, grant, graph, makeFake, scheduleBody, SCOPE_CAL_ONLY, setOrgDefault, tokenFor } from "./helpers.ts";

const day = (hm: string) => `2026-01-07T${hm}:00`;

/** Dave's calendar: busy 09:00-09:30, tentative 10:00-10:30 (private), oof 10:30-10:45, free 09:30-10:00. */
async function setup() {
  const fake = await makeFake();
  const alice = await fullToken(fake, "alice@contoso.test");
  const dave = await fullToken(fake, "dave@contoso.test");
  await createEvent(fake, dave, eventBody("Standup", day("09:00"), day("09:30"), { location: { displayName: "Room 1" }, showAs: "busy" }));
  await createEvent(fake, dave, eventBody("Gap", day("09:30"), day("10:00"), { showAs: "free" }));
  await createEvent(fake, dave, eventBody("Doctor", day("10:00"), day("10:30"), { showAs: "tentative", sensitivity: "private" }));
  await createEvent(fake, dave, eventBody("Away", day("10:30"), day("10:45"), { showAs: "oof" }));
  await createEvent(fake, dave, eventBody("Tomorrow", "2026-01-08T09:00:00", "2026-01-08T10:00:00"));
  const schedule = async (token: string, schedules: string[], path = "/me", extra: Record<string, unknown> = {}) =>
    graph(fake, "POST", `${path}/calendar/getSchedule`, { token, body: scheduleBody(schedules, day("09:00"), day("11:00"), extra) });
  return { fake, alice, dave, schedule };
}

describe("getSchedule", () => {
  it("answers the caller's own schedule in full", async () => {
    const { dave, schedule } = await setup();
    const res = await schedule(dave, ["Dave@contoso.test"]);
    expect(res.status).toBe(200);
    expect(res.body["@odata.context"]).toBe("https://graph.microsoft.com/v1.0/$metadata#Collection(microsoft.graph.scheduleInformation)");
    const [s] = res.body.value;
    expect(s.scheduleId).toBe("Dave@contoso.test");
    expect(s.availabilityView).toBe("2013");
    expect(s.error).toBeUndefined();
    expect(s.scheduleItems.map((i: any) => [i.status, i.subject, i.start.dateTime, i.end.dateTime])).toEqual([
      ["busy", "Standup", "2026-01-07T09:00:00.0000000", "2026-01-07T09:30:00.0000000"],
      ["free", "Gap", "2026-01-07T09:30:00.0000000", "2026-01-07T10:00:00.0000000"],
      ["tentative", "Doctor", "2026-01-07T10:00:00.0000000", "2026-01-07T10:30:00.0000000"],
      ["oof", "Away", "2026-01-07T10:30:00.0000000", "2026-01-07T10:45:00.0000000"],
    ]);
    expect(s.scheduleItems[0]).toMatchObject({ isPrivate: false, location: "Room 1", start: { timeZone: "UTC" } });
    expect(s.scheduleItems[2].isPrivate).toBe(true);
    expect(s.workingHours).toMatchObject({ daysOfWeek: ["monday", "tuesday", "wednesday", "thursday", "friday"], timeZone: { name: "UTC" } });
  });

  it("shows a colleague's free/busy without details under the default sharing", async () => {
    const { alice, schedule } = await setup();
    const [s] = (await schedule(alice, ["dave@contoso.test"])).body.value;
    expect(s.availabilityView).toBe("2013");
    expect(s.scheduleItems).toHaveLength(4);
    for (const item of s.scheduleItems) {
      expect(item.subject).toBeUndefined();
      expect(item.location).toBeUndefined();
    }
  });

  it("adds subject and location from limitedRead up, and private items only for a private-access delegate", async () => {
    const { fake, alice, dave, schedule } = await setup();
    const entry = await grant(fake, dave, "alice@contoso.test", "limitedRead");
    let [s] = (await schedule(alice, ["dave@contoso.test"])).body.value;
    expect(s.scheduleItems[0]).toMatchObject({ subject: "Standup", location: "Room 1" });
    expect(s.scheduleItems[2]).toMatchObject({ isPrivate: true });
    expect(s.scheduleItems[2].subject).toBeUndefined();
    await graph(fake, "PATCH", `/me/calendar/calendarPermissions/${encodeURIComponent(entry.id)}`, { token: dave, body: { role: "delegateWithPrivateEventAccess" } });
    [s] = (await schedule(alice, ["dave@contoso.test"])).body.value;
    expect(s.scheduleItems[2]).toMatchObject({ isPrivate: true, subject: "Doctor" });
  });

  it("answers an unreadable schedule with a per-schedule error, not a failed request", async () => {
    const { fake, alice, dave, schedule } = await setup();
    await setOrgDefault(fake, dave, "none");
    const res = await schedule(alice, ["dave@contoso.test", "nobody@contoso.test", "bob@fabrikam.test", "carol@outlook.test", "gina@example.com", "alice@contoso.test"]);
    expect(res.status).toBe(200);
    const byId = Object.fromEntries(res.body.value.map((s: any) => [s.scheduleId, s]));
    expect(res.body.value.map((s: any) => s.scheduleId)).toEqual(["dave@contoso.test", "nobody@contoso.test", "bob@fabrikam.test", "carol@outlook.test", "gina@example.com", "alice@contoso.test"]);
    for (const id of ["dave@contoso.test", "bob@fabrikam.test", "carol@outlook.test"]) {
      expect(byId[id].error.responseCode, id).toBe("ErrorNoFreeBusyAccess");
      expect(typeof byId[id].error.message).toBe("string");
      expect(byId[id].availabilityView).toBe("");
      expect(byId[id].scheduleItems).toBeUndefined();
    }
    for (const id of ["nobody@contoso.test", "gina@example.com"]) expect(byId[id].error.responseCode, id).toBe("ErrorMailRecipientNotFound");
    expect(byId["alice@contoso.test"].error).toBeUndefined();
    expect(byId["alice@contoso.test"].availabilityView).toBe("0000");
    expect(byId["alice@contoso.test"].scheduleItems).toEqual([]);
  });

  it("anchors the view to the interval boundary and honours availabilityViewInterval", async () => {
    const { dave, fake } = await setup();
    const res = await graph(fake, "POST", "/me/calendar/getSchedule", {
      token: dave,
      body: scheduleBody(["dave@contoso.test"], "2026-01-07T09:15:00Z", "2026-01-07T10:45:00Z", { availabilityViewInterval: 15 }),
    });
    expect(res.body.value[0].availabilityView).toBe("200113");
    const def = await graph(fake, "POST", "/me/calendar/getSchedule", {
      token: dave,
      body: { schedules: ["dave@contoso.test"], startTime: { dateTime: day("09:15"), timeZone: "UTC" }, endTime: { dateTime: day("10:45"), timeZone: "UTC" } },
    });
    expect(def.body.value[0].availabilityView).toBe("2013");
  });

  it("refuses a malformed request", async () => {
    const { fake, dave } = await setup();
    const post = (body: unknown) => graph(fake, "POST", "/me/calendar/getSchedule", { token: dave, body });
    for (const body of [
      { startTime: { dateTime: day("09:00"), timeZone: "UTC" }, endTime: { dateTime: day("10:00"), timeZone: "UTC" } },
      scheduleBody([]),
      scheduleBody(["a@contoso.test"], day("10:00"), day("09:00")),
      scheduleBody(["a@contoso.test"], "nope"),
      scheduleBody(["a@contoso.test"], undefined, undefined, { availabilityViewInterval: 4 }),
      scheduleBody(["a@contoso.test"], undefined, undefined, { availabilityViewInterval: 1441 }),
      scheduleBody(Array.from({ length: 21 }, (_, i) => `u${i}@contoso.test`)),
    ]) {
      expect((await post(body)).status, JSON.stringify(body)).toBe(400);
    }
    const tz = await post(scheduleBody(["a@contoso.test"], undefined, undefined, { startTime: { dateTime: day("09:00"), timeZone: "Pacific Standard Time" } }));
    expect(tz.status).toBe(501);
  });

  it("reads through /users/{id} as the signed-in user, given access to that mailbox", async () => {
    const { fake, alice, dave } = await setup();
    const path = "/users/dave@contoso.test/calendar/getSchedule";
    expect((await graph(fake, "POST", path, { token: alice, body: scheduleBody(["dave@contoso.test"]) })).status).toBe(403);
    await grant(fake, dave, "alice@contoso.test", "write");
    const res = await graph(fake, "POST", path, { token: alice, body: scheduleBody(["dave@contoso.test"], day("09:00"), day("11:00")) });
    expect(res.status).toBe(200);
    expect(res.body.value[0].scheduleItems[0].subject).toBe("Standup");
  });

  it("needs a calendar scope", async () => {
    const { fake } = await setup();
    // Consent is cumulative per account: bob has consented to nothing else.
    const mailOnly = await tokenFor(fake, "bob@fabrikam.test", "openid https://graph.microsoft.com/User.ReadBasic.All");
    const res = await graph(fake, "POST", "/me/calendar/getSchedule", { token: mailOnly, body: scheduleBody(["bob@fabrikam.test"]) });
    expect(res.status).toBe(403);
    const cal = await tokenFor(fake, "alice@contoso.test", SCOPE_CAL_ONLY);
    expect((await graph(fake, "POST", "/me/calendar/getSchedule", { token: cal, body: scheduleBody(["dave@contoso.test"]) })).status).toBe(200);
  });
});

describe("exchange_freebusy_stuck", () => {
  it("answers every schedule ErrorNoFreeBusyAccess while active, and only the stuck mailbox when scoped", async () => {
    const { fake, alice, schedule } = await setup();
    const quirks = await control(fake, "GET", "/quirks");
    expect(quirks.body.available).toContainEqual(expect.objectContaining({ name: "exchange_freebusy_stuck", module: "graph-directory" }));

    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "exchange_freebusy_stuck" }] })).status).toBe(200);
    let res = await schedule(alice, ["dave@contoso.test", "alice@contoso.test"]);
    expect(res.status).toBe(200);
    expect(res.body.value.map((s: any) => s.error?.responseCode)).toEqual(["ErrorNoFreeBusyAccess", "ErrorNoFreeBusyAccess"]);

    await control(fake, "PUT", "/quirks", { quirks: [{ name: "exchange_freebusy_stuck", scope: { accounts: ["dave@contoso.test"] } }] });
    res = await schedule(alice, ["dave@contoso.test", "alice@contoso.test"]);
    expect(res.body.value.map((s: any) => s.error?.responseCode)).toEqual(["ErrorNoFreeBusyAccess", undefined]);

    await control(fake, "PUT", "/quirks", {});
    res = await schedule(alice, ["dave@contoso.test"]);
    expect(res.body.value[0].error).toBeUndefined();
  });
});

describe("getSchedule and recurring events", () => {
  it("counts each occurrence as busy, skips a deleted one and shows a moved one at its new time", async () => {
    const fake = await makeFake();
    const dave = await fullToken(fake, "dave@contoso.test");
    const master = await createEvent(fake, dave, {
      subject: "Daily",
      start: { dateTime: "2026-01-05T09:00:00", timeZone: "UTC" },
      end: { dateTime: "2026-01-05T09:30:00", timeZone: "UTC" },
      recurrence: { pattern: { type: "daily", interval: 1 }, range: { type: "numbered", startDate: "2026-01-05", numberOfOccurrences: 5 } },
    });
    const view = await graph(fake, "GET", "/me/calendarView?startDateTime=2026-01-06T00:00:00Z&endDateTime=2026-01-08T00:00:00Z", { token: dave });
    const [tue, wed] = view.body.value;
    expect(tue.seriesMasterId).toBe(master.id);
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(tue.id)}`, { token: dave });
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(wed.id)}`, {
      token: dave,
      body: { start: { dateTime: "2026-01-07T10:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-07T10:30:00", timeZone: "UTC" } },
    });
    const res = await graph(fake, "POST", "/me/calendar/getSchedule", { token: dave, body: scheduleBody(["dave@contoso.test"], "2026-01-05T00:00:00", "2026-01-10T00:00:00") });
    expect(res.status).toBe(200);
    expect(res.body.value[0].scheduleItems.map((i: any) => i.start.dateTime)).toEqual([
      "2026-01-05T09:00:00.0000000",
      "2026-01-07T10:00:00.0000000",
      "2026-01-08T09:00:00.0000000",
      "2026-01-09T09:00:00.0000000",
    ]);
    expect(res.body.value[0].scheduleItems.map((i: any) => [i.isRecurring, i.isException])).toEqual([
      [true, false],
      [true, true],
      [true, false],
      [true, false],
    ]);
  });
});
