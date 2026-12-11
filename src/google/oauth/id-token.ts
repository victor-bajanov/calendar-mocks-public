/**
 * Google `id_token`s. The token is a well-formed JWT with Google's header
 * (`alg: RS256`, `kid`, `typ: JWT`) and claims, but its signature is
 * deterministic filler of the right length, NOT a verifiable RS256
 * signature, and the fake publishes no JWKS. A consumer that verifies
 * signatures needs a test seam; one that decodes and claim-checks (as most
 * server-side flows that also call userinfo do) sees Google's shape.
 */

import { ALPHABETS, type IdGenerator } from "../../core/ids.ts";
import type { Account } from "../../core/store.ts";
import { OPENID, USERINFO_EMAIL, USERINFO_PROFILE } from "./scopes.ts";
import type { AccountPolicy, OAuthState } from "./state.ts";
import { base64url, base64urlJson, sha256 } from "./wire.ts";

export const ISSUER = "https://accounts.google.com";
const ID_TOKEN_TTL_S = 3600;
/** An RS256 signature is 256 bytes: 342 base64url characters. */
const SIGNATURE_LENGTH = 342;

export interface IdTokenInput {
  state: OAuthState;
  ids: IdGenerator;
  nowMs: number;
  clientId: string;
  account: Account;
  policy: AccountPolicy;
  hd: string | null;
  scopes: readonly string[];
  accessToken: string;
  nonce: string | null;
}

/** The kid, minted once per store so every token of a run names the same key. */
function keyId(state: OAuthState, ids: IdGenerator): string {
  state.keyId ??= ids.token("google.oauth.kid", { length: 40, alphabet: ALPHABETS.hex });
  return state.keyId;
}

/**
 * Mints the id_token, or null when `openid` wasn't granted. Synchronous
 * parts (kid, signature) happen before the hash is awaited, so callers can
 * mint state first and await this after.
 */
export function prepareIdToken(input: IdTokenInput): (() => Promise<string>) | null {
  if (!input.scopes.includes(OPENID)) return null;
  const kid = keyId(input.state, input.ids);
  const signature = input.ids.token("google.oauth.signature", { length: SIGNATURE_LENGTH, alphabet: ALPHABETS.base64url });
  const iat = Math.floor(input.nowMs / 1000);
  return async () => {
    const atHash = base64url((await sha256(input.accessToken)).slice(0, 16));
    const { account, policy } = input;
    const claims: Record<string, unknown> = {
      iss: ISSUER,
      azp: input.clientId,
      aud: input.clientId,
      sub: account.subject,
    };
    if (input.hd !== null) claims.hd = input.hd;
    if (input.scopes.includes(USERINFO_EMAIL)) {
      claims.email = account.address;
      claims.email_verified = policy.verifiedEmail;
    }
    claims.at_hash = atHash;
    if (input.nonce !== null) claims.nonce = input.nonce;
    if (input.scopes.includes(USERINFO_PROFILE)) {
      claims.name = account.displayName;
      if (policy.picture !== null) claims.picture = policy.picture;
      if (policy.givenName !== null) claims.given_name = policy.givenName;
      if (policy.familyName !== null) claims.family_name = policy.familyName;
      if (policy.locale !== null) claims.locale = policy.locale;
    }
    claims.iat = iat;
    claims.exp = iat + ID_TOKEN_TTL_S;
    return `${base64urlJson({ alg: "RS256", kid, typ: "JWT" })}.${base64urlJson(claims)}.${signature}`;
  };
}
