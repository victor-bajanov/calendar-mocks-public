import { describe, expect, it } from "vitest";
import { createEvent, eventBody, fullToken, grant, graph, makeFake } from "./helpers.ts";

const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";
const PROP = "String {00000000-0000-0000-0000-00000000d0d0} Name k";
const EXPAND = `$expand=${encodeURIComponent(`singleValueExtendedProperties($filter=id eq '${PROP}')`)}`;

/** A private meeting and a normal one in dave's calendar; alice reads it with `role`. */
async function world(role: string | null) {
  const fake = await makeFake();
  const alice = await fullToken(fake, "alice@contoso.test");
  const dave = await fullToken(fake, "dave@contoso.test");
  const secret = await createEvent(
    fake,
    dave,
    eventBody("Doctor", "2026-01-07T09:00:00", "2026-01-07T10:00:00", {
      sensitivity: "private",
      showAs: "oof",
      body: { contentType: "text", content: "results" },
      location: { displayName: "Clinic" },
      categories: ["Health"],
      attendees: [{ emailAddress: { address: "bob@fabrikam.test" } }],
      singleValueExtendedProperties: [{ id: PROP, value: "v" }],
      isOnlineMeeting: true,
      transactionId: "tx-secret",
    }),
  );
  const open = await createEvent(fake, dave, eventBody("Standup", "2026-01-07T11:00:00", "2026-01-07T11:15:00", { sensitivity: "confidential" }));
  if (role !== null) await grant(fake, dave, "alice@contoso.test", role);
  return { fake, alice, dave, secret, open };
}

const MASKED = {
  subject: "Private",
  bodyPreview: "",
  sensitivity: "private",
  showAs: "oof",
  categories: [],
  attendees: [],
  location: { displayName: "" },
  start: { dateTime: "2026-01-07T09:00:00.0000000" },
  onlineMeeting: null,
  transactionId: null,
};

describe("private events in another mailbox (Exchange hides them from a reader without private access)", () => {
  for (const role of ["read", "write", "delegateWithoutPrivateEventAccess"]) {
    it(`a ${role} reader sees a private event as its time and free/busy only, on every read route`, async () => {
      const { fake, alice, secret, open } = await world(role);
      const base = "/users/dave@contoso.test";
      const id = encodeURIComponent(secret.id);
      const view = await graph(fake, "GET", `${base}/calendarView?${WINDOW}&${EXPAND}`, { token: alice });
      expect(view.body.value[0]).toMatchObject(MASKED);
      expect(view.body.value[0].body.content).toBe("");
      expect(view.body.value[0]).not.toHaveProperty("singleValueExtendedProperties");
      expect(view.body.value[1]).toMatchObject({ subject: "Standup", sensitivity: "confidential" });
      expect((await graph(fake, "GET", `${base}/events/${id}?${EXPAND}`, { token: alice })).body).toMatchObject(MASKED);
      expect((await graph(fake, "GET", `${base}/events`, { token: alice })).body.value[0]).toMatchObject(MASKED);
      expect((await graph(fake, "GET", `${base}/calendarView/delta?${WINDOW}`, { token: alice })).body.value[0]).toMatchObject(MASKED);
      // The hidden subject can't be searched for either.
      const hit = await graph(fake, "GET", `${base}/events?$filter=${encodeURIComponent("subject eq 'Doctor'")}`, { token: alice });
      expect(hit.body.value).toEqual([]);
      const probe = await graph(fake, "GET", `${base}/events?$filter=${encodeURIComponent("transactionId eq 'tx-secret'")}`, { token: alice });
      expect(probe.body.value).toEqual([]);
      void open;
    });
  }

  it("a delegate with private access, and the owner, see the private event in full", async () => {
    const { fake, alice, dave, secret } = await world("delegateWithPrivateEventAccess");
    const full = { subject: "Doctor", bodyPreview: "results", categories: ["Health"], location: { displayName: "Clinic" }, transactionId: "tx-secret", onlineMeeting: { joinUrl: expect.any(String) } };
    const id = encodeURIComponent(secret.id);
    expect((await graph(fake, "GET", `/users/dave@contoso.test/events/${id}`, { token: alice })).body).toMatchObject(full);
    const own = await graph(fake, "GET", `/me/events/${id}?${EXPAND}`, { token: dave });
    expect(own.body).toMatchObject(full);
    expect(own.body.singleValueExtendedProperties).toEqual([{ id: PROP, value: "v" }]);
  });

  it("a write delegate without private access gets the masked event back from its own PATCH", async () => {
    const { fake, alice, dave, secret } = await world("write");
    const id = encodeURIComponent(secret.id);
    const res = await graph(fake, "PATCH", `/users/dave@contoso.test/events/${id}`, { token: alice, body: { showAs: "busy" } });
    expect(res.status).toBe(200);
    expect(res.body).toMatchObject({ ...MASKED, showAs: "busy" });
    // The stored event keeps its details.
    expect((await graph(fake, "GET", `/me/events/${id}`, { token: dave })).body).toMatchObject({ subject: "Doctor", showAs: "busy" });
  });
});
