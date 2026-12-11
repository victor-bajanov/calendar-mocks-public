/**
 * The fake's JWTs: well-formed compact JWS with an `RS256` header, so a
 * client that decodes them (header, payload, claims) sees what Entra sends.
 *
 * The signature is NOT RSA and cannot be verified with any key: it is a
 * deterministic keyed hash of the signing input (the store's id seed is the
 * key), drawn from the core's id generator and sized like an RS256
 * signature. Only the fake can check it (`verifyFakeJwt`), which is what
 * lets other modules trust a bearer token without sharing state with this
 * one, and makes a token from another seed, or with an edited payload,
 * fail. There is no JWKS endpoint; a client that verifies signatures can't
 * use the fake as is.
 */

import { ALPHABETS, IdGenerator } from "../../core/ids.ts";
import { FAKE_KEY_ID } from "./constants.ts";

export type JwtClaims = Record<string, unknown>;

/** RS256 signatures are 256 bytes: 342 base64url characters unpadded. */
const SIGNATURE_LENGTH = 342;

function base64urlFromBytes(bytes: Uint8Array): string {
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

export function base64urlJson(value: unknown): string {
  return base64urlFromBytes(new TextEncoder().encode(JSON.stringify(value)));
}

function jsonFromBase64url(segment: string): unknown {
  if (!/^[A-Za-z0-9_-]*$/.test(segment)) throw new Error("not base64url");
  const b64 = segment.replace(/-/g, "+").replace(/_/g, "/");
  const binary = atob(b64 + "=".repeat((4 - (b64.length % 4)) % 4));
  return JSON.parse(new TextDecoder().decode(Uint8Array.from(binary, (c) => c.charCodeAt(0))));
}

function fakeSignature(key: string, signingInput: string): string {
  return new IdGenerator(`entra-jwt\u0000${key}`).token(signingInput, { length: SIGNATURE_LENGTH, alphabet: ALPHABETS.base64url });
}

/** Encodes and fake-signs a JWT under `key` (the store's id seed). */
export function signFakeJwt(key: string, payload: JwtClaims, extraHeader: JwtClaims = {}): string {
  const header = { typ: "JWT", alg: "RS256", kid: FAKE_KEY_ID, ...extraHeader };
  const signingInput = `${base64urlJson(header)}.${base64urlJson(payload)}`;
  return `${signingInput}.${fakeSignature(key, signingInput)}`;
}

export type VerifyResult =
  | { ok: true; header: JwtClaims; payload: JwtClaims }
  | { ok: false; reason: "malformed" | "signature" };

/** Decodes a JWT and checks the fake signature under `key`. */
export function verifyFakeJwt(key: string, token: string): VerifyResult {
  const parts = token.split(".");
  if (parts.length !== 3) return { ok: false, reason: "malformed" };
  const [h, p, s] = parts as [string, string, string];
  let header: unknown;
  let payload: unknown;
  try {
    header = jsonFromBase64url(h);
    payload = jsonFromBase64url(p);
  } catch {
    return { ok: false, reason: "malformed" };
  }
  const isObject = (v: unknown): v is JwtClaims => v !== null && typeof v === "object" && !Array.isArray(v);
  if (!isObject(header) || !isObject(payload)) return { ok: false, reason: "malformed" };
  if (s !== fakeSignature(key, `${h}.${p}`)) return { ok: false, reason: "signature" };
  return { ok: true, header, payload };
}
