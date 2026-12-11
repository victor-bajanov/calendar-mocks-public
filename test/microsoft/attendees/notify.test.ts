import { describe, expect, it } from "vitest";
import { graphAttendees, createGraphAttendeesModule } from "../../../src/microsoft/attendees/index.ts";
import { graphDirectory } from "../../../src/microsoft/directory/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar } from "../../../src/microsoft/graph-calendar/index.ts";
import { graphMail } from "../../../src/microsoft/graph-mail/index.ts";
import { graphSubscriptions } from "../../../src/microsoft/subscriptions/index.ts";
import { flush, makeWorld, subBody } from "../subscriptions/helpers.ts";
import { ALICE, BOB, CAROL, copy, createEvent, DAVE, folder, fullToken, GINA, graph, makeFake, meeting, respond, SCOPE_ALL, tokenFor } from "./helpers.ts";

describe("change notifications for attendee copies", () => {
  it("an attendee's subscription hears about their copy; the organiser's hears about responses", async () => {
    const world = await makeWorld([entra, graphCalendar, graphSubscriptions, graphAttendees]);
    const { fake } = world;
    const alice = await tokenFor(fake, ALICE, SCOPE_ALL);
    const dave = await tokenFor(fake, DAVE, SCOPE_ALL);
    const subscribe = async (token: string) => {
      const res = await graph(fake, "POST", "/subscriptions", { token, body: subBody(fake) });
      if (res.status !== 201) throw new Error(JSON.stringify(res.body));
      return res.body.id as string;
    };
    const aliceSub = await subscribe(alice);
    const daveSub = await subscribe(dave);
    world.endpoint.received.length = 0;
    const daveAccount = fake.store.directory.findAccount("microsoft", DAVE)!;

    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    await flush(fake);
    const created = world.notifications().flatMap((n) => n.value);
    expect(created.filter((v) => v.subscriptionId === daveSub).map((v) => [v.changeType, v.resource])).toEqual([["created", `Users/${daveAccount.subject}/Events/${c.id}`]]);
    expect(created.filter((v) => v.subscriptionId === aliceSub).map((v) => v.changeType)).toEqual(["created"]);

    world.endpoint.received.length = 0;
    await respond(fake, dave, c.id, "accept");
    await flush(fake);
    const answered = world.notifications().flatMap((n) => n.value);
    expect(answered.filter((v) => v.subscriptionId === aliceSub).map((v) => v.changeType)).toContain("updated");
    expect(answered.filter((v) => v.subscriptionId === daveSub).map((v) => v.changeType)).toContain("updated");

    world.endpoint.received.length = 0;
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(org.id)}`, { token: alice });
    await flush(fake);
    const cancelled = world.notifications().flatMap((n) => n.value);
    expect(cancelled.filter((v) => v.subscriptionId === daveSub).map((v) => v.changeType)).toEqual(["updated"]);
    expect(cancelled.filter((v) => v.subscriptionId === aliceSub).map((v) => v.changeType)).toEqual(["deleted"]);
  });

  it("a decline is a deletion in the attendee's mailbox", async () => {
    const world = await makeWorld([entra, graphCalendar, graphSubscriptions, graphAttendees]);
    const { fake } = world;
    const alice = await tokenFor(fake, ALICE, SCOPE_ALL);
    const dave = await tokenFor(fake, DAVE, SCOPE_ALL);
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    const res = await graph(fake, "POST", "/subscriptions", { token: dave, body: subBody(fake) });
    world.endpoint.received.length = 0;
    await respond(fake, dave, c.id, "decline");
    await flush(fake);
    expect(world.notifications().flatMap((n) => n.value).filter((v) => v.subscriptionId === res.body.id).map((v) => v.changeType)).toEqual(["deleted"]);
  });
});

describe("meeting mail (Exchange sends a message for each request, update, cancellation and response)", () => {
  it("files requests in the organiser's Sent Items and delivers them to every attendee, Google ones included", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, ALICE);
    const dave = await fullToken(fake, DAVE);
    const carol = await fullToken(fake, CAROL);
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE, CAROL, GINA]));
    const sent = await folder(fake, alice, "sentitems");
    expect(sent).toEqual([{ subject: "Sync", from: ALICE, to: [DAVE, CAROL, GINA] }]);
    expect(await folder(fake, dave, "inbox")).toEqual([{ subject: "Sync", from: ALICE, to: [DAVE, CAROL, GINA] }]);

    const c = await copy(fake, dave, org.iCalUId);
    await respond(fake, dave, c.id, "accept", { sendResponse: true, comment: "yes" });
    await respond(fake, carol, (await copy(fake, carol, org.iCalUId)).id, "tentativelyAccept", { sendResponse: false });
    const inbox = await folder(fake, alice, "inbox");
    expect(inbox).toEqual([{ subject: "Accepted: Sync", from: DAVE, to: [ALICE] }]);
    expect(await folder(fake, dave, "sentitems")).toEqual([{ subject: "Accepted: Sync", from: DAVE, to: [ALICE] }]);

    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, { token: alice, body: { categories: ["x"] } });
    expect(await folder(fake, alice, "sentitems")).toHaveLength(1);
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(org.id)}`, {
      token: alice,
      body: { start: { dateTime: "2026-01-08T09:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-08T10:00:00", timeZone: "UTC" }, attendees: [{ emailAddress: { address: DAVE } }, { emailAddress: { address: BOB } }] },
    });
    const after = await folder(fake, alice, "sentitems");
    expect(after.slice(0, 3)).toEqual(
      expect.arrayContaining([
        { subject: "Canceled: Sync", from: ALICE, to: [CAROL, GINA] },
        { subject: "Sync", from: ALICE, to: [BOB] },
        { subject: "Sync", from: ALICE, to: [DAVE] },
      ]),
    );
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(org.id)}`, { token: alice });
    expect((await folder(fake, alice, "sentitems"))[0]).toEqual({ subject: "Canceled: Sync", from: ALICE, to: [DAVE, BOB] });
  });

  it("sends nothing with mail: false", async () => {
    const fake = await makeFake(undefined, [entra, graphCalendar, graphDirectory, graphMail, createGraphAttendeesModule({ mail: false })]);
    const alice = await fullToken(fake, ALICE);
    await createEvent(fake, alice, meeting("Quiet", [DAVE]));
    expect(await folder(fake, alice, "sentitems")).toEqual([]);
    expect(await copy(fake, await fullToken(fake, DAVE), (await graph(fake, "GET", "/me/events", { token: alice })).body.value[0].iCalUId)).toBeTruthy();
  });
});
