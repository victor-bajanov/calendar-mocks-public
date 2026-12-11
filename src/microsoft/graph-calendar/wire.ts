/**
 * Graph wire details shared by the calendar routes: the `Prefer` header,
 * date-time formats, id shapes, the input-error type and URL building.
 */

import { FakeUnimplementedError, json } from "../../core/errors.ts";

/** The Graph host every route here answers on. */
export const GRAPH_HOST = "graph.microsoft.com";
export const GRAPH_ROOT = `https://${GRAPH_HOST}/v1.0`;

/**
 * A request Graph refuses (bad parameter, bad body): the routes answer it
 * in Graph's error shape with this status and code.
 */
export class GraphInputError extends Error {
  readonly status: number;
  readonly code: string;

  constructor(code: string, message: string, status = 400) {
    super(message);
    this.name = "GraphInputError";
    this.code = code;
    this.status = status;
  }
}

/** What a request's `Prefer` header asked for. */
export interface Prefs {
  /** `IdType="ImmutableId"`: hand back immutable ids rather than REST ids. */
  immutableIds: boolean;
  /** `odata.maxpagesize`, when given. */
  maxPageSize: number | null;
  /** `outlook.body-content-type`, when given. */
  bodyType: "text" | "html" | null;
}

/** Splits a header value on commas outside double quotes. */
function splitPreferences(value: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  for (const ch of value) {
    if (ch === '"') quoted = !quoted;
    if (ch === "," && !quoted) {
      out.push(cur);
      cur = "";
    } else {
      cur += ch;
    }
  }
  out.push(cur);
  return out.map((s) => s.trim()).filter((s) => s !== "");
}

function unquote(v: string): string {
  const t = v.trim();
  return t.length >= 2 && t.startsWith('"') && t.endsWith('"') ? t.slice(1, -1) : t;
}

/**
 * Parses `Prefer`. Models `IdType` (ImmutableId, RestId), `outlook.timezone`
 * (UTC only: every time the fake hands back is UTC, Graph's default),
 * `odata.maxpagesize` and `outlook.body-content-type`. Anything else is a 501.
 */
export function parsePrefer(header: string | null): Prefs {
  const prefs: Prefs = { immutableIds: false, maxPageSize: null, bodyType: null };
  if (header === null) return prefs;
  const refuse = (what: string) => new FakeUnimplementedError({ kind: "header", header: "prefer", what: `Prefer ${what}` });
  for (const pref of splitPreferences(header)) {
    const eq = pref.indexOf("=");
    const name = (eq < 0 ? pref : pref.slice(0, eq)).trim().toLowerCase();
    const value = eq < 0 ? "" : unquote(pref.slice(eq + 1));
    switch (name) {
      case "idtype":
        if (value.toLowerCase() === "immutableid") prefs.immutableIds = true;
        else if (value.toLowerCase() === "restid") prefs.immutableIds = false;
        else throw refuse(pref);
        break;
      case "outlook.timezone":
        if (value.toUpperCase() !== "UTC") throw refuse(`${pref} (only UTC is modelled)`);
        break;
      case "odata.maxpagesize": {
        const n = Number(value);
        if (!/^\d+$/.test(value) || n < 1) throw refuse(pref);
        prefs.maxPageSize = n;
        break;
      }
      case "outlook.body-content-type":
        if (value.toLowerCase() === "text" || value.toLowerCase() === "html") prefs.bodyType = value.toLowerCase() as "text" | "html";
        else throw refuse(pref);
        break;
      default:
        throw refuse(pref);
    }
  }
  return prefs;
}

const DATE_TIME = /^(\d{4})-(\d\d)-(\d\d)T(\d\d):(\d\d)(?::(\d\d)(?:\.(\d{1,7}))?)?(Z|[+-]\d\d:\d\d)?$/i;

/**
 * A Graph date-time to epoch ms: `2026-01-07T09:00:00`, with an optional
 * fraction (up to 7 digits) and an optional `Z` or offset. Without one it
 * is UTC. NaN when it isn't one.
 */
export function parseGraphDateTime(value: string): number {
  const m = DATE_TIME.exec(value.trim());
  if (!m) return NaN;
  const [, y, mo, d, h, mi, s, frac, zone] = m;
  const ms = Date.UTC(Number(y), Number(mo) - 1, Number(d), Number(h), Number(mi), Number(s ?? 0), Number((frac ?? "").padEnd(3, "0").slice(0, 3)));
  if (Number.isNaN(ms)) return NaN;
  if (!zone || zone.toUpperCase() === "Z") return ms;
  const sign = zone.startsWith("-") ? -1 : 1;
  const offsetMin = Number(zone.slice(1, 3)) * 60 + Number(zone.slice(4, 6));
  return ms - sign * offsetMin * 60_000;
}

/** Epoch ms to an event's `dateTime`: `2026-01-07T09:00:00.0000000` (UTC, no zone). */
export function formatEventDateTime(ms: number): string {
  return new Date(ms).toISOString().replace(/\.(\d{3})Z$/, (_, frac: string) => `.${frac}0000`);
}

/** Epoch ms to a timestamp property (`createdDateTime`): seven digits and a `Z`. */
export function formatTimestamp(ms: number): string {
  return `${formatEventDateTime(ms)}Z`;
}

/** The `time` of a response status nobody has set. */
export const NO_RESPONSE_TIME = "0001-01-01T00:00:00Z";

/** Event ids: REST and immutable forms, both base64url with Exchange's prefixes. */
export const REST_ID_PREFIX = "AAMkA";
export const IMMUTABLE_ID_PREFIX = "AAkAL";
const ID_SHAPE = /^AA[A-Za-z0-9_-]{20,}={0,2}$/;

export function isEventIdShape(id: string): boolean {
  return ID_SHAPE.test(id);
}

/** The JSON content type Graph answers with. */
const ODATA_JSON = "application/json; odata.metadata=minimal; odata.streaming=true; IEEE754Compatible=false; charset=utf-8";

export function odata(body: unknown, status = 200): Response {
  return json(body, { status, headers: { "content-type": ODATA_JSON } });
}

/**
 * `base?k=v&...` with keys left as written (`$skip`, not `%24skip`), as
 * Graph writes its links. Values are percent-encoded.
 */
export function buildUrl(base: string, params: readonly (readonly [string, string])[]): string {
  if (params.length === 0) return base;
  return `${base}?${params.map(([k, v]) => `${k}=${encodeURIComponent(v)}`).join("&")}`;
}
