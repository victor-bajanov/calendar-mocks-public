/**
 * Shared fixtures for the Graph attendee tests: a fake with Entra, the Graph
 * calendar, sharing, mail and the attendees module mounted, tokens with
 * every scope these routes ask for, and lookups of a mailbox's copy of a
 * meeting. Not a test file.
 */

import type { Fake, FakeModule } from "../../../src/index.ts";
import { graphAttendees } from "../../../src/microsoft/attendees/index.ts";
import { graphDirectory } from "../../../src/microsoft/directory/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar } from "../../../src/microsoft/graph-calendar/index.ts";
import { graphMail } from "../../../src/microsoft/graph-mail/index.ts";
import { control, createEvent, eventBody, graph, graphErrorCode, makeFake as makeCalendarFake, SEED, tokenFor } from "../graph-calendar/helpers.ts";

export { control, createEvent, eventBody, graph, graphErrorCode, SEED, tokenFor };

const G = "https://graph.microsoft.com/";
export const SCOPE_ALL = ["openid", "profile", "email", "offline_access", "Calendars.ReadWrite", "Calendars.ReadWrite.Shared", "Mail.Read", "Mail.Send"]
  .map((s) => (s.includes(".") ? `${G}${s}` : s))
  .join(" ");

export const ALICE = "alice@contoso.test";
export const DAVE = "dave@contoso.test";
export const BOB = "bob@fabrikam.test";
export const CAROL = "carol@outlook.test";
export const GINA = "gina@example.com";

export const MODULES: FakeModule[] = [entra, graphCalendar, graphDirectory, graphMail, graphAttendees];

export async function makeFake(seed: Record<string, unknown> = SEED, modules: FakeModule[] = MODULES): Promise<Fake> {
  return makeCalendarFake(seed, modules);
}

export function fullToken(fake: Fake, address: string): Promise<string> {
  return tokenFor(fake, address, SCOPE_ALL);
}

export const attendee = (address: string, type = "required") => ({ emailAddress: { address, name: address }, type });

/** A meeting body with these attendees, Wednesday 09:00-10:00 UTC. */
export function meeting(subject: string, attendees: string[], extra: Record<string, unknown> = {}) {
  return eventBody(subject, "2026-01-07T09:00:00", "2026-01-07T10:00:00", { attendees: attendees.map((a) => attendee(a)), ...extra });
}

/** The token holder's copies of the meeting with this iCalUId. */
export async function copies(fake: Fake, token: string, iCalUId: string): Promise<any[]> {
  const res = await graph(fake, "GET", `/me/events?$filter=${encodeURIComponent(`iCalUId eq '${iCalUId}'`)}`, { token });
  if (res.status !== 200) throw new Error(`list failed: ${res.status} ${JSON.stringify(res.body)}`);
  return res.body.value;
}

/** The token holder's one copy of the meeting. */
export async function copy(fake: Fake, token: string, iCalUId: string): Promise<any> {
  const all = await copies(fake, token, iCalUId);
  if (all.length !== 1) throw new Error(`expected one copy, got ${all.length}`);
  return all[0];
}

/** GET of an event in the token holder's mailbox. */
export async function getEvent(fake: Fake, token: string, id: string): Promise<any> {
  return (await graph(fake, "GET", `/me/events/${encodeURIComponent(id)}`, { token })).body;
}

/** {address: response} of an event's attendees. */
export function tracking(ev: any): Record<string, string> {
  return Object.fromEntries(ev.attendees.map((a: any) => [a.emailAddress.address, a.status.response]));
}

/** POSTs an RSVP action on an event of the token holder's mailbox (or `root`). */
export function respond(fake: Fake, token: string, id: string, action: string, body: unknown = { sendResponse: true }, root = "/me") {
  return graph(fake, "POST", `${root}/events/${encodeURIComponent(id)}/${action}`, { token, body });
}

/** A mailbox folder's messages (subject, from, to), newest first. */
export async function folder(fake: Fake, token: string, name: "inbox" | "sentitems"): Promise<{ subject: string; from: string; to: string[] }[]> {
  const res = await graph(fake, "GET", `/me/mailFolders/${name}/messages?$top=100`, { token });
  if (res.status !== 200) throw new Error(`mail failed: ${res.status} ${JSON.stringify(res.body)}`);
  return res.body.value.map((m: any) => ({
    subject: m.subject,
    from: m.from?.emailAddress?.address,
    to: (m.toRecipients ?? []).map((r: any) => r.emailAddress.address),
  }));
}
