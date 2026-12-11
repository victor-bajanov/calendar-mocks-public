/**
 * The Calendar API v3 error envelope: `{error: {errors: [{domain, reason,
 * message}], code, message}}` (no `status` field, unlike the newer Google
 * APIs), and the specific errors the calendar routes answer.
 *
 * Messages are Google's where they are documented or well known
 * (`notFound`, `deleted`, `fullSyncRequired`, `timeRangeEmpty`,
 * `requiredAccessLevel`, `duplicate`). The rest are best guesses with the
 * right status and reason; a recorded-shape test (L8) pins them later.
 */

import { FakeHttpError } from "../../core/errors.ts";

export function apiError(code: number, reason: string, message: string, extra: Record<string, string> = {}, domain = "global"): FakeHttpError {
  return new FakeHttpError(code, { error: { errors: [{ domain, reason, message, ...extra }], code, message } });
}

export const notFound = (): FakeHttpError => apiError(404, "notFound", "Not Found");
export const deleted = (): FakeHttpError => apiError(410, "deleted", "Resource has been deleted");
export const fullSyncRequired = (): FakeHttpError =>
  apiError(410, "fullSyncRequired", "Sync token is no longer valid, a full sync is required.");
export const badRequest = (message = "Bad Request"): FakeHttpError => apiError(400, "badRequest", message);
export const invalid = (message: string): FakeHttpError => apiError(400, "invalid", message);
export const required = (message: string): FakeHttpError => apiError(400, "required", message);
export const timeRangeEmpty = (): FakeHttpError => apiError(400, "timeRangeEmpty", "The specified time range is empty.");
export const duplicate = (): FakeHttpError => apiError(409, "duplicate", "The requested identifier already exists.");
export const writerAccessRequired = (): FakeHttpError =>
  apiError(403, "requiredAccessLevel", "You need to have writer access to this calendar.", {}, "calendar");

/** A query parameter with a value Google refuses. */
export function invalidParameter(name: string, value: string): FakeHttpError {
  return apiError(400, "invalidParameter", `Invalid value '${value}'. Values must match the parameter's format.`, {
    locationType: "parameter",
    location: name,
  });
}

/** A `fields` selection that doesn't parse. */
export function invalidFields(fields: string): FakeHttpError {
  return apiError(400, "invalidParameter", `Invalid field selection ${fields}`, { locationType: "parameter", location: "fields" });
}
