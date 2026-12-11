/**
 * Shared fixtures for the Entra tests: a seeded fake, plain-fetch clients for
 * the authorize and token endpoints, and a JWT decoder. Not a test file
 * (vitest only collects `*.test.ts`).
 */

import { createHash } from "node:crypto";
import { createFake, type Fake, type FakeModule } from "../../../src/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";

export const REAL = Date.UTC(2026, 0, 15, 12);
export const PINNED = Date.UTC(2026, 0, 6, 10);
export const LOGIN = "https://login.microsoftonline.com";
export const TENANT_A = "00000000-0000-0000-0000-0000000000a1";
export const TENANT_B = "00000000-0000-0000-0000-0000000000b1";
export const CLIENT = "00000000-0000-0000-0000-0000000000c1";
export const SECRET = "fake-client-secret-1";
export const REDIRECT = "http://127.0.0.1:9100/oauth/callback";
export const GRAPH = "https://graph.microsoft.com/";
export const SCOPES = ["openid", "profile", "email", "offline_access", `${GRAPH}Calendars.ReadWrite`, `${GRAPH}Mail.Send`];

export const BASE_SEED = {
  tenants: [
    { id: TENANT_A, provider: "microsoft", kind: "entra", domain: "contoso.test", displayName: "Contoso" },
    { id: TENANT_B, provider: "microsoft", kind: "entra", domain: "fabrikam.test", displayName: "Fabrikam" },
  ],
  accounts: [
    { provider: "microsoft", address: "alice@contoso.test", tenant: TENANT_A, displayName: "Alice Example" },
    { provider: "microsoft", address: "bob@fabrikam.test", tenant: TENANT_B, displayName: "Bob Example" },
    { provider: "microsoft", address: "carol@outlook.test", displayName: "Carol Example", attributes: { msa: true } },
  ],
  entra: { applications: [{ clientId: CLIENT, clientSecret: SECRET, redirectUris: [REDIRECT] }] },
};

export async function control(fake: Fake, method: string, path: string, body?: unknown) {
  const res = await fake.handle(
    new Request(`http://127.0.0.1/__fake${path}`, {
      method,
      headers: { "content-type": "application/json" },
      ...(body === undefined ? {} : { body: JSON.stringify(body) }),
    }),
    { allowControl: true },
  );
  return { status: res.status, body: (await res.json()) as any };
}

export async function makeFake(
  seed: Record<string, unknown> = BASE_SEED,
  options: { modules?: FakeModule[]; seedName?: string } = {},
): Promise<Fake> {
  const fake = createFake({
    seed: options.seedName ?? "entra-test",
    clock: { realNow: () => REAL, startAt: PINNED },
    modules: options.modules ?? [entra],
  });
  const res = await control(fake, "POST", "/seed", seed);
  if (res.status !== 200) throw new Error(`seed failed: ${JSON.stringify(res.body)}`);
  return fake;
}

export function authorizeUrl(params: Record<string, string | undefined>, tenant = "common"): string {
  const u = new URL(`${LOGIN}/${tenant}/oauth2/v2.0/authorize`);
  for (const [k, v] of Object.entries(params)) if (v !== undefined) u.searchParams.set(k, v);
  return u.toString();
}

/** A standard authorize request's parameters, overridable. */
export function authParams(over: Record<string, string | undefined> = {}): Record<string, string | undefined> {
  return {
    client_id: CLIENT,
    redirect_uri: REDIRECT,
    response_type: "code",
    scope: SCOPES.join(" "),
    state: "st-1",
    prompt: "select_account",
    ...over,
  };
}

export function authorize(fake: Fake, over: Record<string, string | undefined> = {}, tenant = "common") {
  return fake.handle(new Request(authorizeUrl(authParams(over), tenant)), { caller: "app" });
}

/** The query (or fragment) parameters of a redirect's Location. */
export function redirected(res: Response): { base: string; params: URLSearchParams; fragment: boolean } {
  const location = res.headers.get("location");
  if (res.status !== 302 || !location) throw new Error(`expected a 302 with Location, got ${res.status}`);
  const u = new URL(location);
  const fragment = u.hash.length > 1;
  const params = new URLSearchParams(fragment ? u.hash.slice(1) : u.search);
  return { base: `${u.origin}${u.pathname}`, params, fragment };
}

export async function token(
  fake: Fake,
  form: Record<string, string | undefined>,
  tenant = "common",
  headers: Record<string, string> = {},
) {
  const body = new URLSearchParams();
  for (const [k, v] of Object.entries(form)) if (v !== undefined) body.set(k, v);
  const res = await fake.handle(
    new Request(`${LOGIN}/${tenant}/oauth2/v2.0/token`, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded", ...headers },
      body,
    }),
    { caller: "app" },
  );
  return { status: res.status, headers: res.headers, body: (await res.json()) as any };
}

/** Authorize as `loginHint` and return the code. */
export async function codeFor(fake: Fake, loginHint: string | undefined, over: Record<string, string | undefined> = {}, tenant = "common") {
  const res = await authorize(fake, { login_hint: loginHint, ...over }, tenant);
  const code = redirected(res).params.get("code");
  if (!code) throw new Error(`no code: ${res.headers.get("location")}`);
  return code;
}

export function exchange(fake: Fake, code: string, over: Record<string, string | undefined> = {}, tenant = "common") {
  return token(
    fake,
    { grant_type: "authorization_code", client_id: CLIENT, client_secret: SECRET, code, redirect_uri: REDIRECT, ...over },
    tenant,
  );
}

/** Signs in as `loginHint` all the way to a token response body. */
export async function signIn(fake: Fake, loginHint: string | undefined, over: Record<string, string | undefined> = {}, tenant = "common") {
  const code = await codeFor(fake, loginHint, over, tenant);
  const res = await exchange(fake, code, {}, tenant);
  if (res.status !== 200) throw new Error(`exchange failed: ${JSON.stringify(res.body)}`);
  return res.body as { access_token: string; refresh_token?: string; id_token?: string; scope: string; expires_in: number };
}

function b64urlDecode(s: string): string {
  const b64 = s.replace(/-/g, "+").replace(/_/g, "/");
  return Buffer.from(b64 + "=".repeat((4 - (b64.length % 4)) % 4), "base64").toString("utf8");
}

export function b64urlEncode(s: string): string {
  return Buffer.from(s, "utf8").toString("base64url");
}

export function decodeJwt(jwt: string): { header: any; payload: any; signature: string } {
  const [h, p, s] = jwt.split(".");
  if (h === undefined || p === undefined || s === undefined) throw new Error(`not a JWT: ${jwt}`);
  return { header: JSON.parse(b64urlDecode(h)), payload: JSON.parse(b64urlDecode(p)), signature: s };
}

export function pkce(verifier = "a".repeat(43) + "-verifier") {
  return { verifier, challenge: createHash("sha256").update(verifier).digest("base64url") };
}
