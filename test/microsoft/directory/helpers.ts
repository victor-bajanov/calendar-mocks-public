/**
 * Shared fixtures for the Graph directory and sharing tests: a fake with
 * Entra, the Graph calendar and the directory module mounted, plus tokens
 * carrying the scopes these routes ask for. Not a test file.
 */

import type { Fake } from "../../../src/index.ts";
import { graphDirectory } from "../../../src/microsoft/directory/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar } from "../../../src/microsoft/graph-calendar/index.ts";
import { control, createEvent, eventBody, graph, graphErrorCode, makeFake as makeCalendarFake, SEED, TENANT_A, TENANT_B, tokenFor } from "../graph-calendar/helpers.ts";

export { control, createEvent, eventBody, graph, graphErrorCode, SEED, TENANT_A, TENANT_B, tokenFor };

const G = "https://graph.microsoft.com/";
/** Everything these routes might ask for. Consent is cumulative per account. */
export const SCOPE_ALL = ["openid", "profile", "email", "offline_access", "Calendars.ReadWrite", "Calendars.ReadWrite.Shared", "User.ReadBasic.All"]
  .map((s) => (s.includes(".") ? `${G}${s}` : s))
  .join(" ");
export const SCOPE_CAL_ONLY = `openid ${G}Calendars.ReadWrite`;
export const SCOPE_READ = `openid ${G}Calendars.Read`;

export async function makeFake(seed: Record<string, unknown> = SEED): Promise<Fake> {
  return makeCalendarFake(seed, [entra, graphCalendar, graphDirectory]);
}

/** A token for `address` with every scope these tests need. */
export function fullToken(fake: Fake, address: string): Promise<string> {
  return tokenFor(fake, address, SCOPE_ALL);
}

/** POSTs a calendarPermission on the token holder's own calendar. */
export async function grant(fake: Fake, token: string, address: string, role: string): Promise<any> {
  const res = await graph(fake, "POST", "/me/calendar/calendarPermissions", { token, body: { emailAddress: { address, name: address }, role } });
  if (res.status !== 201) throw new Error(`grant failed: ${res.status} ${JSON.stringify(res.body)}`);
  return res.body;
}

/** The token holder's own permission entries. */
export async function permissions(fake: Fake, token: string): Promise<any[]> {
  const res = await graph(fake, "GET", "/me/calendar/calendarPermissions", { token });
  if (res.status !== 200) throw new Error(`list failed: ${res.status} ${JSON.stringify(res.body)}`);
  return res.body.value;
}

/** PATCHes the "My Organization" entry of the token holder's calendar. */
export async function setOrgDefault(fake: Fake, token: string, role: string): Promise<void> {
  const org = (await permissions(fake, token)).find((p) => p.emailAddress?.name === "My Organization");
  const res = await graph(fake, "PATCH", `/me/calendar/calendarPermissions/${encodeURIComponent(org.id)}`, { token, body: { role } });
  if (res.status !== 200) throw new Error(`patch failed: ${res.status} ${JSON.stringify(res.body)}`);
}

export function scheduleBody(schedules: string[], start = "2026-01-07T09:00:00", end = "2026-01-07T11:00:00", extra: Record<string, unknown> = {}) {
  return { schedules, startTime: { dateTime: start, timeZone: "UTC" }, endTime: { dateTime: end, timeZone: "UTC" }, availabilityViewInterval: 30, ...extra };
}
