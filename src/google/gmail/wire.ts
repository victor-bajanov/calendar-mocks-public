/** Gmail API error bodies (the Google API envelope) and base64url helpers. */

import { FakeHttpError } from "../../core/errors.ts";
import { base64ToBytes, bytesToBase64 } from "./mime.ts";

const STATUS: Record<number, string> = { 400: "INVALID_ARGUMENT", 403: "PERMISSION_DENIED", 404: "NOT_FOUND" };

/** `{error: {code, message, errors: [{message, domain, reason}], status}}`. */
export function gmailError(code: 400 | 403 | 404, message: string, reason: string): FakeHttpError {
  return new FakeHttpError(code, { error: { code, message, errors: [{ message, domain: "global", reason }], status: STATUS[code] } });
}

export const invalidArgument = (message: string) => gmailError(400, message, "invalidArgument");
export const forbidden = (message: string) => gmailError(403, message, "forbidden");
export const notFound = () => gmailError(404, "Requested entity was not found.", "notFound");

/** URL-safe base64 with padding, as Gmail returns `raw` and `body.data`. */
export function toBase64url(bytes: Uint8Array): string {
  return bytesToBase64(bytes).replace(/\+/g, "-").replace(/\//g, "_");
}

/** Accepts URL-safe or standard base64, padded or not; null when it isn't base64. */
export function fromBase64url(data: string): Uint8Array | null {
  if (!/^[A-Za-z0-9+/_-]*={0,2}$/.test(data.replace(/\s/g, ""))) return null;
  try {
    return base64ToBytes(data);
  } catch {
    return null;
  }
}
