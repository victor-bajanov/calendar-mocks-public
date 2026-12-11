import { describe, expect, it } from "vitest";
import { ALICE, BOB, CAROL, copies, copy, createEvent, DAVE, fullToken, getEvent, graph, graphErrorCode, makeFake, meeting, respond, tokenFor, tracking } from "./helpers.ts";

async function invited() {
  const fake = await makeFake();
  const alice = await fullToken(fake, ALICE);
  const dave = await fullToken(fake, DAVE);
  const bob = await fullToken(fake, BOB);
  const carol = await fullToken(fake, CAROL);
  const org = await createEvent(fake, alice, meeting("Sync", [DAVE, BOB, CAROL], { showAs: "oof" }));
  const ids = {
    dave: (await copy(fake, dave, org.iCalUId)).id as string,
    bob: (await copy(fake, bob, org.iCalUId)).id as string,
    carol: (await copy(fake, carol, org.iCalUId)).id as string,
  };
  return { fake, alice, dave, bob, carol, org, ids };
}

describe("accept, tentativelyAccept, decline on an attendee's copy", () => {
  it("answer 202 with no body, set the copy's response and the organiser's tracking", async () => {
    const { fake, alice, dave, bob, carol, org, ids } = await invited();
    const accepted = await respond(fake, dave, ids.dave, "accept", { comment: "see you", sendResponse: true });
    expect(accepted.status).toBe(202);
    expect(accepted.body).toBeNull();
    expect((await respond(fake, bob, ids.bob, "tentativelyAccept", { comment: "" })).status).toBe(202);
    expect((await respond(fake, carol, ids.carol, "decline", { sendResponse: true })).status).toBe(202);

    // Accepted: busy as the organiser has it; tentative: tentative.
    const d = await getEvent(fake, dave, ids.dave);
    expect(d).toMatchObject({ responseStatus: { response: "accepted" }, showAs: "oof" });
    expect(d.responseStatus.time).not.toBe("0001-01-01T00:00:00Z");
    expect(await getEvent(fake, bob, ids.bob)).toMatchObject({ responseStatus: { response: "tentativelyAccepted" }, showAs: "tentative" });
    // Declined: Exchange removes the copy from the attendee's calendar.
    expect((await graph(fake, "GET", `/me/events/${encodeURIComponent(ids.carol)}`, { token: carol })).status).toBe(404);
    expect(await copies(fake, carol, org.iCalUId)).toEqual([]);

    const o = await getEvent(fake, alice, org.id);
    expect(tracking(o)).toEqual({ [DAVE]: "accepted", [BOB]: "tentativelyAccepted", [CAROL]: "declined" });
    expect(o.attendees.every((a: any) => a.status.time !== "0001-01-01T00:00:00Z")).toBe(true);
    expect(typeof Date.parse(o.attendees[0].status.time)).toBe("number");
    expect(o.responseStatus.response).toBe("organizer");
  });

  it("sendResponse: false changes the attendee's copy but sends the organiser nothing", async () => {
    const { fake, alice, dave, org, ids } = await invited();
    expect((await respond(fake, dave, ids.dave, "accept", { sendResponse: false })).status).toBe(202);
    expect((await getEvent(fake, dave, ids.dave)).responseStatus.response).toBe("accepted");
    expect(tracking(await getEvent(fake, alice, org.id))[DAVE]).toBe("none");
  });

  it("a response may change: accept after tentative, then decline", async () => {
    const { fake, alice, dave, org, ids } = await invited();
    await respond(fake, dave, ids.dave, "tentativelyAccept");
    await respond(fake, dave, ids.dave, "accept");
    expect(tracking(await getEvent(fake, alice, org.id))[DAVE]).toBe("accepted");
    await respond(fake, dave, ids.dave, "decline");
    expect(tracking(await getEvent(fake, alice, org.id))[DAVE]).toBe("declined");
  });

  it("works for an attendee whose address is an alias on the invitation", async () => {
    const fake = await makeFake();
    const dave = await fullToken(fake, DAVE);
    const alice = await fullToken(fake, ALICE);
    const org = await createEvent(fake, dave, meeting("Alias", ["AL@contoso.test"]));
    const c = await copy(fake, alice, org.iCalUId);
    await respond(fake, alice, c.id, "accept");
    expect(tracking(await getEvent(fake, dave, org.id))).toEqual({ "AL@contoso.test": "accepted" });
  });

  it("a delegate with write access answers on the attendee's behalf through /users/{id}", async () => {
    const { fake, alice, dave, org, ids } = await invited();
    const perm = await graph(fake, "POST", "/me/calendar/calendarPermissions", { token: dave, body: { emailAddress: { address: ALICE }, role: "write" } });
    expect(perm.status).toBe(201);
    expect((await respond(fake, alice, ids.dave, "accept", { sendResponse: true }, `/users/${DAVE}`)).status).toBe(202);
    expect(tracking(await getEvent(fake, alice, org.id))[DAVE]).toBe("accepted");
  });
});

describe("refusals", () => {
  it("the organiser can't answer their own meeting, nor anyone an event that isn't a meeting", async () => {
    const { fake, alice, org } = await invited();
    const res = await respond(fake, alice, org.id, "accept");
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ErrorInvalidRequest");
    const solo = await createEvent(fake, alice, meeting("Solo", []));
    expect((await respond(fake, alice, solo.id, "decline")).status).toBe(400);
  });

  it("a cancelled copy can't be answered", async () => {
    const { fake, alice, dave, org, ids } = await invited();
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(org.id)}`, { token: alice });
    const res = await respond(fake, dave, ids.dave, "accept");
    expect(res.status).toBe(400);
    expect(graphErrorCode(res)).toBe("ErrorInvalidRequest");
  });

  it("unknown or malformed ids, bad bodies, unmodelled fields, missing scopes, no access", async () => {
    const { fake, alice, dave, bob, ids } = await invited();
    expect(graphErrorCode(await respond(fake, dave, "AAkALnope0000000000000000000000=", "accept"))).toBe("ErrorItemNotFound");
    expect(graphErrorCode(await respond(fake, dave, "nope", "accept"))).toBe("ErrorInvalidIdMalformed");
    const notJson = await graph(fake, "POST", `/me/events/${encodeURIComponent(ids.dave)}/accept`, { token: dave, body: "{" });
    expect(notJson.status).toBe(400);
    expect((await respond(fake, dave, ids.dave, "accept", { sendResponse: "yes" })).status).toBe(400);
    expect((await respond(fake, dave, ids.dave, "accept", { comment: 3 })).status).toBe(400);
    const proposed = await respond(fake, dave, ids.dave, "decline", { proposedNewTime: { start: {}, end: {} } });
    expect(proposed.status).toBe(501);
    // Consent is cumulative, so the read-only caller is one who never consented to more.
    const fresh = await makeFake();
    const org2 = await createEvent(fresh, await fullToken(fresh, ALICE), meeting("RO", [DAVE]));
    const ro = await tokenFor(fresh, DAVE, "openid https://graph.microsoft.com/Calendars.Read");
    const roRes = await respond(fresh, ro, (await copy(fresh, ro, org2.iCalUId)).id, "accept");
    expect(roRes.status).toBe(403);
    expect(graphErrorCode(roRes)).toBe("ErrorAccessDenied");
    // Alice holds only free/busy on Dave's calendar; Bob is in another tenant.
    const denied = await respond(fake, alice, ids.dave, "accept", { sendResponse: true }, `/users/${DAVE}`);
    expect(denied.status).toBe(403);
    expect(graphErrorCode(denied)).toBe("ErrorAccessDenied");
    expect(graphErrorCode(await respond(fake, bob, ids.dave, "accept", { sendResponse: true }, `/users/${DAVE}`))).toBe("ErrorInvalidUser");
  });
});
