/**
 * Shared fixtures for the Graph calendar tests: a fake with Entra and the
 * Graph calendar module mounted, sign-in through the real Entra endpoints,
 * and a plain-fetch Graph client. Not a test file (vitest only collects
 * `*.test.ts`).
 */

import { createFake, type Fake, type FakeModule } from "../../../src/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar } from "../../../src/microsoft/graph-calendar/index.ts";
import { CLIENT, control, REAL, PINNED, REDIRECT, SECRET, signIn as entraSignIn, TENANT_A, TENANT_B } from "../entra/helpers.ts";

export { control, PINNED, REAL, TENANT_A, TENANT_B };

export const GRAPH = "https://graph.microsoft.com/v1.0";
export const PREFER = 'IdType="ImmutableId", outlook.timezone="UTC"';
export const PROP_GUID = "00000000-0000-0000-0000-00000000d0d0";
export const prop = (name: string) => `String {${PROP_GUID}} Name ${name}`;

export const SEED = {
  tenants: [
    { id: TENANT_A, provider: "microsoft", kind: "entra", domain: "contoso.test", displayName: "Contoso" },
    { id: TENANT_B, provider: "microsoft", kind: "entra", domain: "fabrikam.test", displayName: "Fabrikam" },
  ],
  accounts: [
    { provider: "microsoft", address: "alice@contoso.test", tenant: TENANT_A, displayName: "Alice Example", aliases: ["al@contoso.test"] },
    { provider: "microsoft", address: "dave@contoso.test", tenant: TENANT_A, displayName: "Dave Example" },
    { provider: "microsoft", address: "bob@fabrikam.test", tenant: TENANT_B, displayName: "Bob Example" },
    { provider: "microsoft", address: "carol@outlook.test", displayName: "Carol Example", attributes: { msa: true } },
    { provider: "google", address: "gina@example.com", displayName: "Gina Example" },
  ],
  entra: { applications: [{ clientId: CLIENT, clientSecret: SECRET, redirectUris: [REDIRECT] }] },
};

export const SCOPE_RW = "openid profile email offline_access https://graph.microsoft.com/Calendars.ReadWrite";
export const SCOPE_RO = "openid https://graph.microsoft.com/Calendars.Read";
export const SCOPE_SHARED = "openid https://graph.microsoft.com/Calendars.ReadWrite.Shared";

export async function makeFake(seed: Record<string, unknown> = SEED, modules: FakeModule[] = [entra, graphCalendar]): Promise<Fake> {
  const fake = createFake({ seed: "graph-calendar-test", clock: { realNow: () => REAL, startAt: PINNED }, modules });
  const res = await control(fake, "POST", "/seed", seed);
  if (res.status !== 200) throw new Error(`seed failed: ${JSON.stringify(res.body)}`);
  return fake;
}

/** An access token for `address` with `scope` (default Calendars.ReadWrite). */
export async function tokenFor(fake: Fake, address: string, scope = SCOPE_RW): Promise<string> {
  return (await entraSignIn(fake, address, { scope })).access_token;
}

export interface GraphOptions {
  token?: string;
  body?: unknown;
  /** The Prefer header; null sends none. Default `PREFER`. */
  prefer?: string | null;
  headers?: Record<string, string>;
  linkBase?: string;
  caller?: string;
}

export interface GraphResult {
  status: number;
  headers: Headers;
  body: any;
}

/** A Graph call: `path` is relative to `/v1.0`, or an absolute URL (a link). */
export async function graph(fake: Fake, method: string, path: string, opts: GraphOptions = {}): Promise<GraphResult> {
  const url = /^https?:\/\//.test(path) ? path : `${GRAPH}${path}`;
  const headers: Record<string, string> = { ...(opts.headers ?? {}) };
  if (opts.token !== undefined) headers.authorization = `Bearer ${opts.token}`;
  const prefer = opts.prefer === undefined ? PREFER : opts.prefer;
  if (prefer !== null) headers.prefer = prefer;
  if (opts.body !== undefined) headers["content-type"] = "application/json";
  const res = await fake.handle(
    new Request(url, { method, headers, ...(opts.body !== undefined ? { body: typeof opts.body === "string" ? opts.body : JSON.stringify(opts.body) } : {}) }),
    { caller: opts.caller ?? "app", ...(opts.linkBase ? { linkBase: opts.linkBase } : {}) },
  );
  const text = await res.text();
  return { status: res.status, headers: res.headers, body: text === "" ? null : JSON.parse(text) };
}

/** A minimal event body for POST /events. */
export function eventBody(subject: string, start: string, end: string, extra: Record<string, unknown> = {}) {
  return { subject, start: { dateTime: start, timeZone: "UTC" }, end: { dateTime: end, timeZone: "UTC" }, ...extra };
}

/** Creates an event in `path`'s mailbox (default /me) and returns the created body. */
export async function createEvent(fake: Fake, token: string, body: unknown, path = "/me"): Promise<any> {
  const res = await graph(fake, "POST", `${path}/events`, { token, body });
  if (res.status !== 201) throw new Error(`create failed: ${res.status} ${JSON.stringify(res.body)}`);
  return res.body;
}

/** Asserts a Graph error body's shape and returns its code. */
export function graphErrorCode(res: GraphResult): string {
  const e = res.body?.error;
  if (!e || typeof e.code !== "string" || typeof e.message !== "string" || typeof e.innerError?.["request-id"] !== "string") {
    throw new Error(`not a Graph error body: ${JSON.stringify(res.body)}`);
  }
  return e.code;
}
