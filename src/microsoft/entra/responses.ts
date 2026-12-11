/**
 * Entra's response shapes: the token endpoint's error JSON, the error page
 * the sign-in UI shows when it can't trust the redirect URI (or the error is
 * for the person, not the app), and the authorize redirect in each
 * `response_mode`.
 */

import { FakeHttpError } from "../../core/errors.ts";
import type { IdGenerator } from "../../core/ids.ts";
import type { Clock } from "../../core/clock.ts";

export interface ResponseDeps {
  readonly clock: Clock;
  readonly ids: IdGenerator;
}

/** Entra's error timestamp format: `2026-01-06 10:00:00Z`. */
function timestamp(clock: Clock): string {
  return `${clock.iso().slice(0, 19).replace("T", " ")}Z`;
}

/** An AADSTS description with the trailer Entra appends, and its parts. */
export function describe(deps: ResponseDeps, code: number, message: string) {
  const trace = deps.ids.uuid("entra.trace");
  const correlation = deps.ids.uuid("entra.correlation");
  const ts = timestamp(deps.clock);
  return {
    description: `AADSTS${code}: ${message} Trace ID: ${trace} Correlation ID: ${correlation} Timestamp: ${ts}`,
    trace,
    correlation,
    ts,
  };
}

/** A token-endpoint error, thrown as its JSON response. */
export function tokenError(
  deps: ResponseDeps,
  status: number,
  error: string,
  code: number,
  message: string,
  extra: Record<string, string> = {},
): FakeHttpError {
  const d = describe(deps, code, message);
  return new FakeHttpError(
    status,
    {
      error,
      error_description: d.description,
      error_codes: [code],
      timestamp: d.ts,
      trace_id: d.trace,
      correlation_id: d.correlation,
      error_uri: `https://login.microsoftonline.com/error?code=${code}`,
      ...extra,
    },
    { "cache-control": "no-store, no-cache", pragma: "no-cache" },
  );
}

export function escapeHtml(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
}

/** The sign-in UI's error page: shown to the person, never redirected. */
export function errorPage(deps: ResponseDeps, code: number, message: string): Response {
  const d = describe(deps, code, message);
  const html =
    `<!DOCTYPE html><html><head><title>Sign in to your account</title></head><body>` +
    `<h1>Sorry, but we're having trouble signing you in.</h1>` +
    `<p id="error-code">AADSTS${code}</p><p id="error-description">${escapeHtml(d.description)}</p>` +
    `</body></html>`;
  return new Response(html, { status: 400, headers: { "content-type": "text/html; charset=utf-8" } });
}

export type ResponseMode = "query" | "fragment" | "form_post";

export interface RedirectTarget {
  redirectUri: string;
  mode: ResponseMode;
  state: string | null;
}

/** Sends `params` (plus `state`) back to the app in the target's response mode. */
export function respondToApp(target: RedirectTarget, params: Record<string, string>): Response {
  const all: [string, string][] = Object.entries(params);
  if (target.state !== null) all.push(["state", target.state]);
  if (target.mode === "form_post") {
    const inputs = all.map(([k, v]) => `<input type="hidden" name="${escapeHtml(k)}" value="${escapeHtml(v)}" />`).join("");
    const html =
      `<html><head><title>Working...</title></head><body>` +
      `<form method="POST" name="hiddenform" action="${escapeHtml(target.redirectUri)}">${inputs}` +
      `<noscript><p>Script is disabled. Click Submit to continue.</p><input type="submit" value="Submit" /></noscript></form>` +
      `<script language="javascript">document.forms[0].submit();</script></body></html>`;
    return new Response(html, { status: 200, headers: { "content-type": "text/html; charset=utf-8" } });
  }
  const url = new URL(target.redirectUri);
  if (target.mode === "fragment") {
    url.hash = new URLSearchParams(all).toString();
  } else {
    for (const [k, v] of all) url.searchParams.set(k, v);
  }
  return new Response(null, { status: 302, headers: { location: url.toString() } });
}

/** A protocol error sent back to the app (`error`, `error_description`). */
export function redirectError(
  deps: ResponseDeps,
  target: RedirectTarget,
  error: string,
  code: number,
  message: string,
  extra: Record<string, string> = {},
): Response {
  const d = describe(deps, code, message);
  return respondToApp(target, { error, error_description: d.description, ...extra });
}
