import { createFake, defineModule, googleCalendarData, type CalendarChange, type Fake, type FakeModule, type FetchLike } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { googleCalendar } from "../../../src/google/calendar/index.ts";
import { googleChannels } from "../../../src/google/channels/index.ts";
import { googleAttendees } from "../../../src/google/attendees/index.ts";
import { ALICE, BOB, START, call, control, ok, seed, token, type Json } from "../calendar/helpers.ts";

export { ALICE, BOB, START, advance, call, control, googleError, insert, ok, seed, timed, token, type Json } from "../calendar/helpers.ts";

export const CAROL = "carol@example.test";
/** An address no account of the fake answers to. */
export const GUEST = "guest@external.example.net";
export const HOOK = "http://127.0.0.1:9999/v1/hook";

export interface Received {
  url: string;
  headers: Record<string, string>;
}

export interface World {
  fake: Fake;
  received: Received[];
  /** Every change the calendar data announced, in order. */
  changes: CalendarChange[];
  alice: string;
  bob: string;
  carol: string;
}

/** OAuth, Calendar, channels and attendees; Alice, Bob and Carol, with a token each. */
export async function world(options: { modules?: FakeModule[]; seed?: Record<string, unknown> } = {}): Promise<World> {
  const w = { received: [], changes: [] } as unknown as World;
  const outbound: FetchLike = async (input, init) => {
    const req = new Request(input, init);
    w.received.push({ url: req.url, headers: Object.fromEntries(req.headers) });
    return new Response(null, { status: 200 });
  };
  const recorder = defineModule({
    name: "test.recorder",
    setup(ctx) {
      googleCalendarData(ctx).onChange((change) => w.changes.push(change));
    },
  });
  w.fake = createFake({
    seed: "g6",
    clock: { realNow: () => START, startAt: START },
    modules: [googleOAuth, googleCalendar, googleChannels, recorder, googleAttendees, ...(options.modules ?? [])],
    outbound,
  });
  await seed(w.fake, {
    googleOAuth: {
      clients: [{ clientId: "client-web", clientSecret: "secret-web", type: "web", redirectUris: ["https://app.example.test/cb"] }],
      accounts: [
        { email: ALICE, name: "Alice Example" },
        { email: BOB, name: "Bob Example" },
        { email: CAROL, name: "Carol Example" },
      ],
    },
    ...(options.seed ?? {}),
  });
  w.alice = await token(w.fake, ALICE);
  w.bob = await token(w.fake, BOB);
  w.carol = await token(w.fake, CAROL);
  return w;
}

export const eventPath = (id: string, calendarId = "primary"): string => `/calendars/${encodeURIComponent(calendarId)}/events/${id}`;

export function get(fake: Fake, accessToken: string, id: string, calendarId = "primary"): Promise<Json> {
  return ok(call(fake, accessToken, "GET", eventPath(id, calendarId)));
}

export function patch(fake: Fake, accessToken: string, id: string, body: Json, query: Record<string, string> = {}): Promise<Response> {
  return call(fake, accessToken, "PATCH", eventPath(id), { body, query });
}

export function remove(fake: Fake, accessToken: string, id: string, query: Record<string, string> = {}): Promise<Response> {
  return call(fake, accessToken, "DELETE", eventPath(id), { query });
}

/** The meeting Alice organises: Bob, Carol and an external guest, 09:00-10:00 on Jan 7. */
export function meeting(extra: Json = {}): Json {
  return {
    summary: "Weekly sync",
    location: "Room 1",
    start: { dateTime: "2026-01-07T09:00:00Z" },
    end: { dateTime: "2026-01-07T10:00:00Z" },
    attendees: [{ email: ALICE, responseStatus: "accepted" }, { email: BOB }, { email: CAROL }, { email: GUEST }],
    ...extra,
  };
}

/** `email`'s responseStatus in a rendered event. */
export function status(event: Json, email: string): string | undefined {
  return (event.attendees as Json[] | undefined)?.find((a) => a.email === email)?.responseStatus;
}

/** The rendered attendees with `email` answering `responseStatus` (what a guest's client sends back). */
export function answer(event: Json, email: string, responseStatus: string, extra: Json = {}): Json[] {
  return (event.attendees as Json[]).map((a) => (a.email === email ? { ...a, responseStatus, ...extra } : a));
}

export async function notifications(fake: Fake): Promise<Json[]> {
  const body = await ok(control(fake, "GET", "/__fake/outbox?source=google.attendees"));
  return body.outboxes["google.attendees"] as Json[];
}

/** Flushes the webhook dispatcher and returns the pushes that arrived since the last call. */
export async function pushes(w: World): Promise<Received[]> {
  await ok(control(w.fake, "POST", "/__fake/webhooks/flush", {}));
  return w.received.splice(0);
}

export function watch(fake: Fake, accessToken: string, id: string): Promise<Json> {
  return ok(call(fake, accessToken, "POST", "/calendars/primary/events/watch", { body: { id, type: "web_hook", address: HOOK } }));
}
