import { createFake, type Fake } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { googleCalendar } from "../../../src/google/calendar/index.ts";
import { googleSharing } from "../../../src/google/sharing/index.ts";
import { START, call, control, ok, seed, type Json } from "../calendar/helpers.ts";

export { ALICE, BOB, START, advance, call, control, googleError, insert, ok, seed, timed, token, type Json } from "../calendar/helpers.ts";

const P = "https://www.googleapis.com/auth/";
export const SHARING_SCOPES = {
  acls: `${P}calendar.acls`,
  aclsReadonly: `${P}calendar.acls.readonly`,
  calendarList: `${P}calendar.calendarlist`,
  calendarListReadonly: `${P}calendar.calendarlist.readonly`,
  freebusy: `${P}calendar.freebusy`,
  events: `${P}calendar.events`,
} as const;

export const CAROL = "carol@corp.example.test";
export const DAVE = "dave@corp.example.test";

/** A fake with OAuth, Calendar and sharing, and four accounts (Alice, Bob, Carol, Dave; the last two share a domain). */
export async function setup(extraSeed: Record<string, unknown> = {}): Promise<Fake> {
  const fake = createFake({ seed: "g5", clock: { realNow: () => START, startAt: START }, modules: [googleOAuth, googleCalendar, googleSharing] });
  await seed(fake, {
    googleOAuth: {
      clients: [{ clientId: "client-web", clientSecret: "secret-web", type: "web", redirectUris: ["https://app.example.test/cb"] }],
      accounts: [
        { email: "alice@example.test", name: "Alice Example" },
        { email: "bob@example.test", name: "Bob Example" },
        { email: CAROL, name: "Carol Corp" },
        { email: DAVE, name: "Dave Corp" },
      ],
    },
    ...extraSeed,
  });
  return fake;
}

export const acl = (calendarId: string): string => `/calendars/${encodeURIComponent(calendarId)}/acl`;
export const rulePath = (calendarId: string, ruleId: string): string => `${acl(calendarId)}/${encodeURIComponent(ruleId)}`;
export const events = (calendarId: string): string => `/calendars/${encodeURIComponent(calendarId)}/events`;
export const listEntry = (calendarId: string): string => `/users/me/calendarList/${encodeURIComponent(calendarId)}`;

/** `owner` gives `grantee` `role` on the owner's primary calendar; returns the rule. */
export async function share(fake: Fake, ownerToken: string, grantee: string, role: string, calendarId = "primary"): Promise<Json> {
  return ok(call(fake, ownerToken, "POST", acl(calendarId), { body: { role, scope: { type: "user", value: grantee } } }));
}

export async function freeBusy(fake: Fake, accessToken: string, ids: string[], min = "2026-01-07T00:00:00Z", max = "2026-01-08T00:00:00Z"): Promise<Json> {
  return ok(call(fake, accessToken, "POST", "/freeBusy", { body: { timeMin: min, timeMax: max, items: ids.map((id) => ({ id })) } }));
}

export async function setQuirks(fake: Fake, body: unknown): Promise<Json> {
  return ok(control(fake, "PUT", "/__fake/quirks", body));
}
