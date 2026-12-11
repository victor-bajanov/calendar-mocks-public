import { createFake, type Fake } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { googleCalendar } from "../../../src/google/calendar/index.ts";

export const BASE = "https://www.googleapis.com/calendar/v3";
export const START = Date.UTC(2026, 0, 6, 10);

const P = "https://www.googleapis.com/auth/";
export const SCOPES = {
  calendar: `${P}calendar`,
  readonly: `${P}calendar.readonly`,
  events: `${P}calendar.events`,
  eventsReadonly: `${P}calendar.events.readonly`,
  eventsOwned: `${P}calendar.events.owned`,
  freebusy: `${P}calendar.freebusy`,
  calendarList: `${P}calendar.calendarlist`,
  gmailSend: `${P}gmail.send`,
} as const;

export const ALICE = "alice@example.test";
export const BOB = "bob@example.test";

export async function control(fake: Fake, method: string, path: string, body?: unknown): Promise<Response> {
  return fake.handle(
    new Request(`http://127.0.0.1${path}`, {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );
}

export async function seed(fake: Fake, body: unknown): Promise<Response> {
  const res = await control(fake, "POST", "/__fake/seed", body);
  if (res.status !== 200) throw new Error(`seed failed ${res.status}: ${await res.text()}`);
  return res;
}

/** A fresh access token for `address` with `scopes`, minted through the OAuth module's control call. */
export async function token(fake: Fake, address: string, scopes: readonly string[] = [SCOPES.calendar]): Promise<string> {
  const res = await control(fake, "POST", "/__fake/google/oauth/grants", { address, clientId: "client-web", scopes });
  if (res.status !== 200) throw new Error(`grant failed ${res.status}: ${await res.text()}`);
  return ((await res.json()) as { access_token: string }).access_token;
}

/** A fake with OAuth and Calendar, one client, and two accounts (Alice, Bob). */
export async function setup(extraSeed: Record<string, unknown> = {}): Promise<Fake> {
  const fake = createFake({ seed: "g2", clock: { realNow: () => START, startAt: START }, modules: [googleOAuth, googleCalendar] });
  await seed(fake, {
    googleOAuth: {
      clients: [{ clientId: "client-web", clientSecret: "secret-web", type: "web", redirectUris: ["https://app.example.test/cb"] }],
      accounts: [
        { email: ALICE, name: "Alice Example" },
        { email: BOB, name: "Bob Example" },
      ],
    },
    ...extraSeed,
  });
  return fake;
}

export interface CallOptions {
  query?: Record<string, string | string[]>;
  body?: unknown;
  headers?: Record<string, string>;
}

/** Calls the Calendar API as `accessToken` (null: no Authorization header). */
export async function call(fake: Fake, accessToken: string | null, method: string, path: string, options: CallOptions = {}): Promise<Response> {
  const url = new URL(`${BASE}${path}`);
  for (const [k, v] of Object.entries(options.query ?? {})) {
    for (const one of Array.isArray(v) ? v : [v]) url.searchParams.append(k, one);
  }
  const headers: Record<string, string> = { ...(options.headers ?? {}) };
  if (accessToken !== null) headers.authorization = `Bearer ${accessToken}`;
  if (options.body !== undefined) headers["content-type"] = "application/json";
  return fake.fetch(url.toString(), {
    method,
    headers,
    ...(options.body === undefined ? {} : { body: JSON.stringify(options.body) }),
  });
}

export type Json = Record<string, any>;

export async function ok(res: Response | Promise<Response>, status = 200): Promise<Json> {
  const r = await res;
  const text = await r.text();
  if (r.status !== status) throw new Error(`expected ${status}, got ${r.status}: ${text}`);
  return text === "" ? {} : (JSON.parse(text) as Json);
}

/** Inserts an event on `calendarId` and returns the created resource. */
export async function insert(fake: Fake, accessToken: string, body: Json, calendarId = "primary", query: Record<string, string> = {}): Promise<Json> {
  return ok(call(fake, accessToken, "POST", `/calendars/${encodeURIComponent(calendarId)}/events`, { body, query }));
}

export function timed(summary: string, start: string, end: string, extra: Json = {}): Json {
  return { summary, start: { dateTime: start }, end: { dateTime: end }, ...extra };
}

/** Google's Calendar API error envelope. */
export function googleError(code: number, reason: string, message: string, domain = "global"): Json {
  return { error: { errors: [{ domain, reason, message }], code, message } };
}

export async function advance(fake: Fake, ms: number): Promise<void> {
  const res = await control(fake, "POST", "/__fake/clock", { advanceMs: ms });
  if (res.status !== 200) throw new Error(`clock failed ${res.status}`);
}
