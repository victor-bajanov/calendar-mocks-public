/**
 * The capture format: one JSON file per HTTP exchange. A recorder writes raw
 * captures in it; the scrubber reads them and writes scrubbed recordings in
 * the same format. See README.md in this directory.
 */

export const FORMAT = "calendar-mocks/exchange/v1";

/** Header values by lower-case name; a repeated header is an array. */
export type Headers = Record<string, string | string[]>;

/**
 * A message body. Raw captures normally use `text` (the body as received);
 * the scrubber writes `json` for a JSON body and `form` for a urlencoded form
 * so the scrubbed diff reads as data. `null` is no body.
 */
export type Body =
  | null
  | { text: string }
  | { json: unknown }
  | { form: Record<string, string> };

export interface CapturedRequest {
  method: string;
  url: string;
  headers: Headers;
  body: Body;
}

export interface CapturedResponse {
  status: number;
  headers: Headers;
  body: Body;
}

export interface Exchange {
  format: typeof FORMAT;
  request: CapturedRequest;
  response: CapturedResponse;
}

class CaptureError extends Error {}

function isObject(v: unknown): v is Record<string, unknown> {
  return typeof v === "object" && v !== null && !Array.isArray(v);
}

function headers(v: unknown, where: string): Headers {
  if (!isObject(v)) throw new CaptureError(`${where} must be an object`);
  const out: Headers = {};
  for (const [name, value] of Object.entries(v)) {
    const ok =
      typeof value === "string" ||
      (Array.isArray(value) && value.every((x) => typeof x === "string"));
    if (!ok) throw new CaptureError(`${where}.${name} must be a string or string[]`);
    out[name.toLowerCase()] = value as string | string[];
  }
  return out;
}

function body(v: unknown, where: string): Body {
  if (v === null || v === undefined) return null;
  if (typeof v === "string") return { text: v };
  if (isObject(v)) {
    const keys = Object.keys(v);
    if (keys.length === 1) {
      if (typeof v.text === "string") return { text: v.text };
      if ("json" in v) return { json: v.json };
      if (isObject(v.form) && Object.values(v.form).every((x) => typeof x === "string")) {
        return { form: v.form as Record<string, string> };
      }
    }
  }
  throw new CaptureError(`${where} must be null, a string, {text}, {json} or {form}`);
}

/** Validates one parsed capture file. Throws with the offending field. */
export function parseExchange(raw: unknown): Exchange {
  if (!isObject(raw) || raw.format !== FORMAT) {
    throw new CaptureError(`format must be "${FORMAT}"`);
  }
  const req = raw.request;
  const res = raw.response;
  if (!isObject(req)) throw new CaptureError("request must be an object");
  if (typeof req.method !== "string" || req.method === "") {
    throw new CaptureError("request.method must be a string");
  }
  if (typeof req.url !== "string" || !/^[a-z][a-z0-9+.-]*:\/\//i.test(req.url)) {
    throw new CaptureError("request.url must be an absolute URL");
  }
  const request: CapturedRequest = {
    method: req.method.toUpperCase(),
    url: req.url,
    headers: headers(req.headers ?? {}, "request.headers"),
    body: body(req.body, "request.body"),
  };
  if (!isObject(res)) throw new CaptureError("response must be an object");
  if (typeof res.status !== "number" || !Number.isInteger(res.status)) {
    throw new CaptureError("response.status must be an integer");
  }
  const response: CapturedResponse = {
    status: res.status,
    headers: headers(res.headers ?? {}, "response.headers"),
    body: body(res.body, "response.body"),
  };
  return { format: FORMAT, request, response };
}
