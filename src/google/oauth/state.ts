/**
 * The Google OAuth module's state (one JSON-plain store slot) and the
 * operations on it that several routes share: grants, token minting, token
 * lookup and revocation.
 *
 * A grant is one account's authorisation of one client (Google's
 * user-client grant): its scopes are everything the user has consented to
 * for that client. Refresh and access tokens each carry the scope set they
 * were issued with and point at their grant; revoking any token of a grant
 * removes the grant and every token of it, as Google's revoke does.
 */

import type { Account, Directory, Json } from "../../core/store.ts";
import type { IdGenerator } from "../../core/ids.ts";
import { ALPHABETS } from "../../core/ids.ts";
import { BASIC_SCOPES, normaliseScope, MODELLED_SCOPES } from "./scopes.ts";

export const PROVIDER = "google";

/** Google access tokens live an hour; the token response says 3599. */
export const ACCESS_TOKEN_TTL_S = 3599;
/** Authorization codes: RFC 6749's recommended maximum. */
export const CODE_TTL_MS = 10 * 60 * 1000;

export type ClientType = "web" | "installed";

export interface Client {
  clientId: string;
  clientSecret: string;
  /** "web": exact redirect URIs only. "installed": also any loopback port (Google's desktop-app flow). */
  type: ClientType;
  redirectUris: string[];
}

export interface CodeRecord {
  clientId: string;
  subject: string;
  redirectUri: string;
  scopes: string[];
  codeChallenge: string | null;
  codeChallengeMethod: "S256" | "plain" | null;
  nonce: string | null;
  /** Whether the exchange returns a refresh token (offline + first or forced consent). */
  refresh: boolean;
  expiresAtMs: number;
}

export interface Grant {
  id: string;
  clientId: string;
  subject: string;
  scopes: string[];
}

export interface RefreshRecord {
  grantId: string;
  scopes: string[];
}

export interface AccessRecord {
  grantId: string;
  scopes: string[];
  expiresAtMs: number;
}

export interface OAuthState {
  clients: Record<string, Client>;
  codes: Record<string, CodeRecord>;
  grants: Record<string, Grant>;
  refreshTokens: Record<string, RefreshRecord>;
  accessTokens: Record<string, AccessRecord>;
  /** The `kid` every id_token names; minted on first use. */
  keyId: string | null;
}

export function emptyState(): OAuthState {
  return { clients: {}, codes: {}, grants: {}, refreshTokens: {}, accessTokens: {}, keyId: null };
}

/** How a Google account behaves at sign-in, read from its directory attributes. */
export interface AccountPolicy {
  verifiedEmail: boolean;
  /** Scopes the user unticks on the consent screen (a partial grant). */
  deniedScopes: string[];
  /** The user presses Cancel: authorize redirects with `access_denied`. */
  denyConsent: boolean;
  givenName: string | null;
  familyName: string | null;
  picture: string | null;
  locale: string | null;
}

function str(v: Json | undefined): string | null {
  return typeof v === "string" ? v : null;
}

export function accountPolicy(account: Account): AccountPolicy {
  const a = account.attributes;
  return {
    verifiedEmail: a.verifiedEmail !== false,
    deniedScopes: Array.isArray(a.deniedScopes) ? a.deniedScopes.filter((s): s is string => typeof s === "string") : [],
    denyConsent: a.denyConsent === true,
    givenName: str(a.givenName),
    familyName: str(a.familyName),
    picture: str(a.picture),
    locale: str(a.locale),
  };
}

/** Validates and normalises a denied-scope list; throws on a basic or unknown scope. */
export function checkDeniedScopes(value: unknown, what: string): string[] {
  if (!Array.isArray(value) || !value.every((s) => typeof s === "string")) throw new Error(`${what} must be a list of scopes`);
  return value.map((raw: string) => {
    const s = normaliseScope(raw);
    if (BASIC_SCOPES.has(s)) throw new Error(`${what}: ${raw} is a sign-in scope, which the consent screen never lets a user untick`);
    if (!MODELLED_SCOPES.has(s)) throw new Error(`${what}: unknown scope ${raw}`);
    return s;
  });
}

/** The Workspace domain of an account (Google's `hd`), if it's in a Workspace tenant. */
export function hostedDomain(directory: Directory, account: Account): string | null {
  if (account.tenant === null) return null;
  const t = directory.getTenant(account.tenant);
  return t && t.kind === "workspace" ? t.domain : null;
}

export function findGrant(state: OAuthState, clientId: string, subject: string): Grant | undefined {
  return Object.values(state.grants).find((g) => g.clientId === clientId && g.subject === subject);
}

/** Records consent to `scopes` for (client, account), creating the grant on first consent. */
export function consent(state: OAuthState, ids: IdGenerator, clientId: string, subject: string, scopes: readonly string[]): Grant {
  let grant = findGrant(state, clientId, subject);
  if (!grant) {
    grant = { id: ids.token("google.oauth.grant", { length: 16 }), clientId, subject, scopes: [] };
    state.grants[grant.id] = grant;
  }
  for (const s of scopes) if (!grant.scopes.includes(s)) grant.scopes.push(s);
  return grant;
}

export interface Issued {
  accessToken: string;
  refreshToken: string | null;
  scopes: string[];
}

export function issueTokens(
  state: OAuthState,
  ids: IdGenerator,
  nowMs: number,
  grant: Grant,
  scopes: readonly string[],
  withRefresh: boolean,
): Issued {
  const accessToken = ids.token("google.oauth.access", { length: 150, alphabet: ALPHABETS.base64url, prefix: "ya29." });
  state.accessTokens[accessToken] = { grantId: grant.id, scopes: [...scopes], expiresAtMs: nowMs + ACCESS_TOKEN_TTL_S * 1000 };
  let refreshToken: string | null = null;
  if (withRefresh) {
    refreshToken = ids.token("google.oauth.refresh", { length: 99, alphabet: ALPHABETS.base64url, prefix: "1//0" });
    state.refreshTokens[refreshToken] = { grantId: grant.id, scopes: [...scopes] };
  }
  return { accessToken, refreshToken, scopes: [...scopes] };
}

/** The live access token's record and grant, or undefined (unknown, expired, revoked). */
export function liveAccessToken(state: OAuthState, token: string, nowMs: number): { record: AccessRecord; grant: Grant } | undefined {
  const record = Object.hasOwn(state.accessTokens, token) ? state.accessTokens[token] : undefined;
  if (!record || nowMs >= record.expiresAtMs) return undefined;
  const grant = state.grants[record.grantId];
  return grant ? { record, grant } : undefined;
}

/** Removes a grant and every token issued under it. */
export function revokeGrant(state: OAuthState, grantId: string): void {
  delete state.grants[grantId];
  for (const [t, r] of Object.entries(state.refreshTokens)) if (r.grantId === grantId) delete state.refreshTokens[t];
  for (const [t, r] of Object.entries(state.accessTokens)) if (r.grantId === grantId) delete state.accessTokens[t];
}
