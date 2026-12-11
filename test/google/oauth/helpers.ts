import { createFake, type Fake } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";

export const AUTH = "https://accounts.google.com/o/oauth2/v2/auth";
export const TOKEN = "https://oauth2.googleapis.com/token";
export const REVOKE = "https://oauth2.googleapis.com/revoke";
export const USERINFO_V2 = "https://www.googleapis.com/oauth2/v2/userinfo";
export const USERINFO_OIDC = "https://openidconnect.googleapis.com/v1/userinfo";

export const WEB = { clientId: "client-web", clientSecret: "secret-web", redirect: "https://app.example.test/oauth/callback" };
export const DESKTOP = { clientId: "client-desktop", clientSecret: "secret-desktop" };

export const CAL_EVENTS = "https://www.googleapis.com/auth/calendar.events";
export const CAL_ACLS = "https://www.googleapis.com/auth/calendar.acls";
export const GMAIL_SEND = "https://www.googleapis.com/auth/gmail.send";
export const USERINFO_EMAIL = "https://www.googleapis.com/auth/userinfo.email";
export const USERINFO_PROFILE = "https://www.googleapis.com/auth/userinfo.profile";

export const START = Date.UTC(2026, 0, 6, 10);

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

/** A fake with the module, two clients and two accounts (one in a Workspace tenant). */
export async function setup(): Promise<Fake> {
  const fake = createFake({ seed: "g1", clock: { realNow: () => START, startAt: START }, modules: [googleOAuth] });
  await seed(fake, {
    tenants: [{ id: "t-work", provider: "google", kind: "workspace", domain: "work.example.test" }],
    googleOAuth: {
      clients: [
        { clientId: WEB.clientId, clientSecret: WEB.clientSecret, type: "web", redirectUris: [WEB.redirect] },
        { clientId: DESKTOP.clientId, clientSecret: DESKTOP.clientSecret, type: "installed" },
      ],
      accounts: [
        { email: "alice@example.test", name: "Alice Example", givenName: "Alice", familyName: "Example" },
        { email: "bob@work.example.test", name: "Bob Work", tenant: "t-work" },
      ],
    },
  });
  return fake;
}

export function authorizeUrl(params: Record<string, string>): string {
  const u = new URL(AUTH);
  const defaults: Record<string, string> = {
    client_id: WEB.clientId,
    redirect_uri: WEB.redirect,
    response_type: "code",
    scope: ["openid", "email", CAL_EVENTS].join(" "),
    access_type: "offline",
    state: "st-1",
  };
  for (const [k, v] of Object.entries({ ...defaults, ...params })) if (v !== "") u.searchParams.set(k, v);
  return u.toString();
}

/** Runs authorize and returns the redirect's query, failing on anything but a 302. */
export async function authorize(fake: Fake, params: Record<string, string> = {}): Promise<URLSearchParams> {
  const res = await fake.fetch(authorizeUrl({ login_hint: "alice@example.test", ...params }));
  if (res.status !== 302) throw new Error(`authorize answered ${res.status}: ${await res.text()}`);
  return new URL(res.headers.get("location")!).searchParams;
}

export function form(fields: Record<string, string>, headers: Record<string, string> = {}): RequestInit {
  return {
    method: "POST",
    headers: { "content-type": "application/x-www-form-urlencoded", ...headers },
    body: new URLSearchParams(fields).toString(),
  };
}

export async function exchange(fake: Fake, code: string, extra: Record<string, string> = {}): Promise<Response> {
  return fake.fetch(
    TOKEN,
    form({
      grant_type: "authorization_code",
      code,
      client_id: WEB.clientId,
      client_secret: WEB.clientSecret,
      redirect_uri: WEB.redirect,
      ...extra,
    }),
  );
}

export interface TokenBody {
  access_token: string;
  expires_in: number;
  refresh_token?: string;
  scope: string;
  token_type: string;
  id_token?: string;
}

/** authorize + exchange, returning the token response body. */
export async function signIn(fake: Fake, params: Record<string, string> = {}): Promise<TokenBody> {
  const q = await authorize(fake, params);
  const res = await exchange(fake, q.get("code")!);
  if (res.status !== 200) throw new Error(`exchange answered ${res.status}: ${await res.text()}`);
  return (await res.json()) as TokenBody;
}

export function b64url(bytes: Uint8Array): string {
  return Buffer.from(bytes).toString("base64url");
}

export async function s256(verifier: string): Promise<string> {
  return b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier))));
}

export function decodeJwt(jwt: string): { header: Record<string, unknown>; claims: Record<string, unknown>; signature: string } {
  const [h, c, s] = jwt.split(".");
  return {
    header: JSON.parse(Buffer.from(h!, "base64url").toString()) as Record<string, unknown>,
    claims: JSON.parse(Buffer.from(c!, "base64url").toString()) as Record<string, unknown>,
    signature: s!,
  };
}

export function bearer(token: string): RequestInit {
  return { headers: { authorization: `Bearer ${token}` } };
}
