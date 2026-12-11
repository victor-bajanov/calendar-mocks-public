/**
 * Google's wire shapes for errors and tokens: the OAuth endpoints' flat
 * `{error, error_description}`, the Google API envelope
 * (`{error: {code, message, errors, status}}`) with its `WWW-Authenticate`
 * header, the HTML error page the consent screen shows, and the base64url
 * and SHA-256 helpers the token formats need (web-standard APIs only).
 */

import { FakeHttpError, json } from "../../core/errors.ts";

const NO_STORE = { "cache-control": "no-cache, no-store, max-age=0, must-revalidate", pragma: "no-cache" };

/** A token-endpoint style success: JSON, never cached. */
export function tokenJson(body: unknown): Response {
  return json(body, { headers: NO_STORE });
}

/** The OAuth endpoints' error body, e.g. 400 `{error:"invalid_grant", error_description:"Bad Request"}`. */
export function oauthError(status: number, error: string, description: string, extra: Record<string, string> = {}): FakeHttpError {
  return new FakeHttpError(status, { error, error_description: description, ...extra }, NO_STORE);
}

const REALM = 'Bearer realm="https://accounts.google.com/"';
const CREDENTIAL_HINT =
  "Expected OAuth 2 access token, login cookie or other valid authentication credential. See https://developers.google.com/identity/sign-in/web/devconsole-project.";

/** Google API 401 with no credentials: "Login Required". */
export function loginRequired(): FakeHttpError {
  return new FakeHttpError(
    401,
    {
      error: {
        code: 401,
        message: `Request is missing required authentication credential. ${CREDENTIAL_HINT}`,
        errors: [{ message: "Login Required.", domain: "global", reason: "required", location: "Authorization", locationType: "header" }],
        status: "UNAUTHENTICATED",
      },
    },
    { "www-authenticate": REALM },
  );
}

/** Google API 401 for an unknown, expired or revoked token: "Invalid Credentials". */
export function invalidCredentials(): FakeHttpError {
  return new FakeHttpError(
    401,
    {
      error: {
        code: 401,
        message: `Request had invalid authentication credentials. ${CREDENTIAL_HINT}`,
        errors: [{ message: "Invalid Credentials", domain: "global", reason: "authError", location: "Authorization", locationType: "header" }],
        status: "UNAUTHENTICATED",
      },
    },
    { "www-authenticate": `${REALM}, error="invalid_token"` },
  );
}

/** The `metadata` of a Google API error's ErrorInfo: the service, and the RPC method when the fake maps the call. */
export interface GoogleApiMethod {
  service?: string;
  method?: string;
}

const CALENDAR_RPC: [string, RegExp, string][] = [
  ["POST", /^\/calendars\/[^/]+\/events\/watch$/, "Events.Watch"],
  ["GET", /^\/calendars\/[^/]+\/events$/, "Events.List"],
  ["POST", /^\/calendars\/[^/]+\/events$/, "Events.Insert"],
  ["GET", /^\/calendars\/[^/]+\/events\/[^/]+$/, "Events.Get"],
  ["PATCH", /^\/calendars\/[^/]+\/events\/[^/]+$/, "Events.Patch"],
  ["PUT", /^\/calendars\/[^/]+\/events\/[^/]+$/, "Events.Update"],
  ["DELETE", /^\/calendars\/[^/]+\/events\/[^/]+$/, "Events.Delete"],
  ["POST", /^\/freeBusy$/, "Freebusy.Query"],
  ["GET", /^\/users\/me\/calendarList$/, "CalendarList.List"],
  ["POST", /^\/users\/me\/calendarList$/, "CalendarList.Insert"],
  ["GET", /^\/users\/me\/calendarList\/[^/]+$/, "CalendarList.Get"],
  ["DELETE", /^\/users\/me\/calendarList\/[^/]+$/, "CalendarList.Delete"],
  ["GET", /^\/calendars\/[^/]+\/acl$/, "Acl.List"],
  ["POST", /^\/calendars\/[^/]+\/acl$/, "Acl.Insert"],
  ["GET", /^\/calendars\/[^/]+\/acl\/[^/]+$/, "Acl.Get"],
  ["PATCH", /^\/calendars\/[^/]+\/acl\/[^/]+$/, "Acl.Patch"],
  ["PUT", /^\/calendars\/[^/]+\/acl\/[^/]+$/, "Acl.Update"],
  ["DELETE", /^\/calendars\/[^/]+\/acl\/[^/]+$/, "Acl.Delete"],
  ["POST", /^\/channels\/stop$/, "Channels.Stop"],
];

const GMAIL_RPC: [string, RegExp, string][] = [
  ["POST", /^\/messages\/send$/, "SendMessage"],
  ["GET", /^\/messages$/, "ListMessages"],
  ["GET", /^\/messages\/[^/]+$/, "GetMessage"],
];

/**
 * The service and RPC method Google names in a 403's ErrorInfo metadata
 * (`calendar-json.googleapis.com` / `calendar.v3.Events.List`, `gmail.googleapis.com`
 * / `caribou.api.proto.MailboxService.SendMessage`). A call the table doesn't
 * map names the service only.
 */
export function googleApiMethod(request: Request): GoogleApiMethod {
  const { pathname } = new URL(request.url);
  const verb = request.method.toUpperCase();
  const find = (table: [string, RegExp, string][], rest: string) => table.find(([m, rx]) => m === verb && rx.test(rest))?.[2];
  const cal = /^\/calendar\/v3(\/.*)$/.exec(pathname);
  if (cal) {
    const m = find(CALENDAR_RPC, cal[1]!);
    return { service: "calendar-json.googleapis.com", ...(m ? { method: `calendar.v3.${m}` } : {}) };
  }
  const mail = /^\/gmail\/v1\/users\/[^/]+(\/.*)$/.exec(pathname);
  if (mail) {
    const m = find(GMAIL_RPC, mail[1]!);
    return { service: "gmail.googleapis.com", ...(m ? { method: `caribou.api.proto.MailboxService.${m}` } : {}) };
  }
  return {};
}

/** Google API 403 for a token lacking every acceptable scope. */
export function insufficientScope(acceptable: readonly string[], api: GoogleApiMethod = {}): FakeHttpError {
  const metadata = Object.keys(api).length > 0 ? { metadata: api } : {};
  return new FakeHttpError(
    403,
    {
      error: {
        code: 403,
        message: "Request had insufficient authentication scopes.",
        errors: [{ message: "Insufficient Permission", domain: "global", reason: "insufficientPermissions" }],
        status: "PERMISSION_DENIED",
        details: [{ "@type": "type.googleapis.com/google.rpc.ErrorInfo", reason: "ACCESS_TOKEN_SCOPE_INSUFFICIENT", domain: "googleapis.com", ...metadata }],
      },
    },
    { "www-authenticate": `${REALM}, error="insufficient_scope", scope="${acceptable.join(" ")}"` },
  );
}

function escapeHtml(s: string): string {
  return s.replace(/[&<>"']/g, (c) => `&#${c.charCodeAt(0)};`);
}

/**
 * The page Google's authorize endpoint shows instead of redirecting, when it
 * can't trust the redirect or the request is malformed ("Error 400: ...").
 */
export function errorPage(status: number, error: string, description: string): Response {
  const title = `Error ${status}: ${error}`;
  const body =
    `<!doctype html><html lang="en"><head><meta charset="utf-8"><title>${escapeHtml(title)}</title></head>` +
    `<body><h1>Access blocked: Authorization Error</h1><p>${escapeHtml(title)}</p><p>${escapeHtml(description)}</p></body></html>`;
  return new Response(body, { status, headers: { "content-type": "text/html; charset=utf-8", ...NO_STORE } });
}

export function base64url(bytes: Uint8Array): string {
  let binary = "";
  for (const b of bytes) binary += String.fromCharCode(b);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

export function base64urlJson(value: unknown): string {
  return base64url(new TextEncoder().encode(JSON.stringify(value)));
}

export async function sha256(text: string): Promise<Uint8Array> {
  return new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text)));
}
