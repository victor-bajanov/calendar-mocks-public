import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { defineModule } from "../../../src/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar, graphCalendars, type GraphCalendarWrite } from "../../../src/microsoft/graph-calendar/index.ts";
import { control, createEvent, eventBody, graph, makeFake, prop, SEED, tokenFor } from "./helpers.ts";

const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";

describe("seed section graphCalendar", () => {
  it("creates events in the named mailboxes, in Graph's POST shape", async () => {
    const fake = await makeFake({
      ...SEED,
      graphCalendar: {
        events: [
          { mailbox: "alice@contoso.test", ...eventBody("Seeded", "2026-01-07T09:00:00", "2026-01-07T10:00:00"), showAs: "oof", singleValueExtendedProperties: [{ id: prop("k"), value: "v" }] },
          { mailbox: "dave@contoso.test", ...eventBody("Dave", "2026-01-07T09:00:00", "2026-01-07T10:00:00"), iCalUId: "040000008200E00074C5B7101A82E00800000000AA" },
        ],
      },
    });
    const token = await tokenFor(fake, "alice@contoso.test");
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token });
    expect(res.body.value).toHaveLength(1);
    expect(res.body.value[0]).toMatchObject({ subject: "Seeded", showAs: "oof" });
    const dave = await tokenFor(fake, "dave@contoso.test");
    const d = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token: dave });
    expect(d.body.value[0].iCalUId).toBe("040000008200E00074C5B7101A82E00800000000AA");
  });

  it("rejects the whole seed for an unknown mailbox or an unmodelled field", async () => {
    const fake = await makeFake();
    for (const ev of [
      { mailbox: "nobody@contoso.test", ...eventBody("X", "2026-01-07T09:00:00", "2026-01-07T10:00:00") },
      { mailbox: "alice@contoso.test", ...eventBody("X", "2026-01-07T09:00:00", "2026-01-07T10:00:00"), recurrence: {} },
    ]) {
      const res = await control(fake, "POST", "/seed", { graphCalendar: { events: [ev] } });
      expect(res.status).toBeGreaterThanOrEqual(400);
    }
    const token = await tokenFor(fake, "alice@contoso.test");
    expect((await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token })).body.value).toEqual([]);
  });
});

describe("snapshots", () => {
  it("keep events, both id forms and delta links valid across export and import", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test");
    const ev = await createEvent(fake, token, eventBody("Kept", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const delta = await graph(fake, "GET", `/me/calendarView/delta?${WINDOW}`, { token });
    const snap = fake.exportSnapshot();
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    fake.importSnapshot(snap);
    expect((await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token })).status).toBe(200);
    const next = await graph(fake, "GET", delta.body["@odata.deltaLink"], { token });
    expect(next.status).toBe(200);
    expect(next.body.value).toEqual([]);
  });
});

describe("the graphCalendars service (extension points for later modules)", () => {
  it("tells listeners about every write with the mailbox, the kind and the event before and after", async () => {
    const writes: GraphCalendarWrite[] = [];
    const listener = defineModule({
      name: "test-listener",
      setup(ctx) {
        graphCalendars(ctx).onWrite((w) => writes.push(w));
      },
    });
    const fake = await makeFake(SEED, [entra, graphCalendar, listener]);
    const token = await tokenFor(fake, "alice@contoso.test");
    const ev = await createEvent(fake, token, eventBody("W", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    await graph(fake, "PATCH", `/me/events/${encodeURIComponent(ev.id)}`, { token, body: { subject: "W2" } });
    await graph(fake, "DELETE", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    expect(writes.map((w) => [w.kind, w.owner.address, w.before?.subject ?? null, w.after?.subject ?? null])).toEqual([
      ["create", "alice@contoso.test", null, "W"],
      ["update", "alice@contoso.test", "W", "W2"],
      ["delete", "alice@contoso.test", "W2", null],
    ]);
    expect(writes[0]!.after!.immutableId).toBe(ev.id);
  });

  it("creates a copy in another mailbox with a given iCalUId and organiser (attendee copies)", async () => {
    let service: ReturnType<typeof graphCalendars> | undefined;
    const probe = defineModule({
      name: "test-probe",
      setup(ctx) {
        service = graphCalendars(ctx);
      },
    });
    const fake = await makeFake(SEED, [entra, graphCalendar, probe]);
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const dave = fake.store.directory.findAccount("microsoft", "dave@contoso.test")!;
    const token = await tokenFor(fake, "alice@contoso.test");
    const ev = await createEvent(fake, token, eventBody("Meet", "2026-01-07T09:00:00", "2026-01-07T10:00:00", { attendees: [{ emailAddress: { address: "dave@contoso.test" } }] }));
    const copy = service!.create(dave, eventBody("Meet", "2026-01-07T09:00:00", "2026-01-07T10:00:00"), {
      iCalUId: ev.iCalUId,
      organizer: { name: alice.displayName, address: alice.address },
      responseStatus: { response: "notResponded", time: "0001-01-01T00:00:00Z" },
    });
    expect(service!.findByICalUId(dave, ev.iCalUId).map((e) => e.immutableId)).toEqual([copy.immutableId]);
    const daveToken = await tokenFor(fake, "dave@contoso.test");
    const res = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent(`iCalUId eq '${ev.iCalUId}'`)}`, { token: daveToken });
    expect(res.body.value).toHaveLength(1);
    expect(res.body.value[0]).toMatchObject({
      isOrganizer: false,
      organizer: { emailAddress: { address: "alice@contoso.test" } },
      responseStatus: { response: "notResponded" },
    });
    expect(res.body.value[0].id).not.toBe(ev.id);
  });
});

describe("the graphCalendars service: write and read hooks for attendees and sharing", () => {
  const probeModule = (onSetup: (s: ReturnType<typeof graphCalendars>) => void) =>
    defineModule({
      name: "test-probe",
      setup(ctx) {
        onSetup(graphCalendars(ctx));
      },
    });

  it("mutate changes stored-only fields as one update, with a new changeKey, and tags the write with its origin", async () => {
    let service: ReturnType<typeof graphCalendars> | undefined;
    const writes: GraphCalendarWrite[] = [];
    const fake = await makeFake(SEED, [entra, graphCalendar, probeModule((s) => ((service = s), s.onWrite((w) => writes.push(w))))]);
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const token = await tokenFor(fake, "alice@contoso.test");
    const ev = await createEvent(fake, token, eventBody("Meet", "2026-01-07T09:00:00", "2026-01-07T10:00:00", { attendees: [{ emailAddress: { address: "dave@contoso.test" } }] }));
    const out = service!.mutate(
      alice,
      ev.id,
      (e) => {
        e.isCancelled = true;
        e.responseStatus = { response: "accepted", time: "2026-01-06T00:00:00Z" };
        e.attendees[0]!.status = { response: "declined", time: "2026-01-06T00:00:00Z" };
      },
      { origin: "test" },
    );
    expect(out).toMatchObject({ isCancelled: true, responseStatus: { response: "accepted" } });
    expect(service!.mutate(alice, "AAkALnope0000000000000000000=", () => undefined)).toBeUndefined();
    const res = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token });
    expect(res.body).toMatchObject({ isCancelled: true, responseStatus: { response: "accepted" }, attendees: [{ status: { response: "declined" } }] });
    expect(res.body.changeKey).not.toBe(ev.changeKey);
    const last = writes.at(-1)!;
    expect([last.kind, last.origin, last.before!.isCancelled, last.after!.isCancelled]).toEqual(["update", "test", false, true]);
    expect(writes[0]!.origin).toBeUndefined();
  });

  it("create runs an init hook on the new event before it is stored", async () => {
    let service: ReturnType<typeof graphCalendars> | undefined;
    const fake = await makeFake(SEED, [entra, graphCalendar, probeModule((s) => (service = s))]);
    const dave = fake.store.directory.findAccount("microsoft", "dave@contoso.test")!;
    const copy = service!.create(dave, eventBody("Copy", "2026-01-07T09:00:00", "2026-01-07T10:00:00"), {
      init: (e) => {
        e.joinUrl = "https://teams.example.com/join/1";
        e.isOnlineMeeting = true;
        e.onlineMeetingProvider = "teamsForBusiness";
      },
    });
    expect(service!.get(dave, copy.immutableId)!.joinUrl).toBe("https://teams.example.com/join/1");
  });

  it("read views shape what another principal reads on every read route, never the owner's own reads", async () => {
    const fake = await makeFake(SEED, [
      entra,
      graphCalendar,
      probeModule((s) => {
        s.addAccessRule(({ principal }) => principal.address === "dave@contoso.test");
        s.addReadView(({ principal, owner, event }) => (principal.address === owner.address ? event : { ...event, subject: event.subject.toUpperCase() }));
      }),
    ]);
    const alice = await tokenFor(fake, "alice@contoso.test");
    const dave = await tokenFor(fake, "dave@contoso.test", "openid https://graph.microsoft.com/Calendars.ReadWrite.Shared");
    const ev = await createEvent(fake, alice, eventBody("quiet", "2026-01-07T09:00:00", "2026-01-07T10:00:00"));
    const base = "/users/alice@contoso.test";
    const subjects = async (token: string, root: string) => [
      (await graph(fake, "GET", `${root}/calendarView?${WINDOW}`, { token })).body.value[0].subject,
      (await graph(fake, "GET", `${root}/events`, { token })).body.value[0].subject,
      (await graph(fake, "GET", `${root}/events/${encodeURIComponent(ev.id)}`, { token })).body.subject,
      (await graph(fake, "GET", `${root}/calendarView/delta?${WINDOW}`, { token })).body.value[0].subject,
    ];
    expect(await subjects(dave, base)).toEqual(["QUIET", "QUIET", "QUIET", "QUIET"]);
    expect(await subjects(alice, "/me")).toEqual(["quiet", "quiet", "quiet", "quiet"]);
    // $filter sees what the reader sees.
    const filtered = await graph(fake, "GET", `${base}/events?$filter=${encodeURIComponent("subject eq 'quiet'")}`, { token: dave });
    expect(filtered.body.value).toHaveLength(1);
    const exact = await graph(fake, "GET", `${base}/events?$filter=${encodeURIComponent("subject eq 'QUIET'")}&$select=subject`, { token: dave });
    expect(exact.body.value.map((e: any) => e.subject)).toEqual(["QUIET"]);
    // The PATCH response a writer gets back is the view too.
    const patched = await graph(fake, "PATCH", `${base}/events/${encodeURIComponent(ev.id)}`, { token: dave, body: { subject: "louder" } });
    expect(patched.body.subject).toBe("LOUDER");
  });
});

describe("package entry point", () => {
  it("exports the module, the service and the Graph host", () => {
    expect(pkg.graphCalendar.name).toBe("graph-calendar");
    expect(typeof pkg.graphCalendars).toBe("function");
    expect(pkg.GRAPH_HOST).toBe("graph.microsoft.com");
  });
});
