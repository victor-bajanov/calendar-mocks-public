/**
 * Opaque tokens: a JSON value as unpadded base64url, safe in a query string
 * (Google `pageToken`/`syncToken`, Graph `$skiptoken`/`$deltatoken`).
 * Self-contained, so a token stays valid across a snapshot export and import
 * without the store holding a table of them. Not signed: the fake validates
 * a token's contents where it matters (change log, paging) instead.
 * Runtime-neutral (`btoa`/`atob`, `TextEncoder`), no `node:buffer`.
 */

import type { Json } from "../core/store.ts";

const URL_SAFE = /^[A-Za-z0-9_-]+$/;

export function encodeToken(value: Json): string {
  const bytes = new TextEncoder().encode(JSON.stringify(value));
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

/** The JSON value in `token`, or undefined when it isn't one of ours. */
export function decodeToken(token: string): Json | undefined {
  if (!URL_SAFE.test(token)) return undefined;
  try {
    const binary = atob(token.replace(/-/g, "+").replace(/_/g, "/"));
    const bytes = Uint8Array.from(binary, (c) => c.charCodeAt(0));
    return JSON.parse(new TextDecoder("utf-8", { fatal: true }).decode(bytes)) as Json;
  } catch {
    return undefined;
  }
}
