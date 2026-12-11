/**
 * The fail-closed outbound router: hand it every request the system under
 * test makes, and it sends the upstream hosts it knows to their fake and
 * refuses everything else with `599 {"error":"local_e2e_outbound_refused"}`.
 * Nothing here ever reaches the network: there is no fallthrough to `fetch`.
 *
 * Runtime-neutral (a function from `Request` to `Response`). The rules:
 *
 * - The URL's host (`hostname[:port]`, lowercased) must be a key of the
 *   host map. A non-default port is a different host.
 * - IP literals are refused, loopback included, and can't be map keys.
 * - `https:` only, except plain `http:` to a mapped loopback name
 *   (`localhost`), e.g. a local webhook receiver.
 * - Redirects are never followed here: a 3xx goes back to the caller, whose
 *   runtime follows it with a new request that comes through the router
 *   again.
 * - The fake is called with `allowControl: false`, so the system under test
 *   can never reach the `/__fake` control plane.
 */

import { isLoopbackHost } from "../core/control.ts";
import type { HandleContext } from "../core/fake.ts";

export const OUTBOUND_REFUSED_STATUS = 599;
export const OUTBOUND_REFUSED_ERROR = "local_e2e_outbound_refused";

/** A fake (anything with `handle`) or a plain handler. */
export type OutboundTarget =
  | { handle(request: Request, context?: HandleContext): Promise<Response> }
  | ((request: Request, context: HandleContext) => Promise<Response>);

/** `invalid_request`: a URL or method no standard `Request` takes (credentials in the URL, CONNECT, TRACE). */
export type OutboundRefusalReason = "unknown_host" | "ip_literal" | "insecure_scheme" | "invalid_request";

export interface OutboundRefusal {
  /** `hostname[:port]` as the URL gives it (IPv6 in brackets). */
  host: string;
  method: string;
  url: string;
  reason: OutboundRefusalReason;
}

export interface OutboundRouterOptions {
  /** Upstream host (`hostname` or `hostname:port`) → the fake that serves it. */
  hosts: ReadonlyMap<string, OutboundTarget> | Readonly<Record<string, OutboundTarget>>;
  /** The journal's caller label for these requests. Default "app". */
  caller?: string;
  /** Hears every refusal. Default: one JSON line on stderr. */
  onRefuse?: (refusal: OutboundRefusal) => void;
}

/** The shape of a `Request` from any realm (Miniflare hands over its own undici's). */
export interface RequestLike {
  url: string;
  method: string;
  headers: Iterable<[string, string]>;
  arrayBuffer(): Promise<ArrayBuffer>;
}

export type OutboundRouter = (request: Request | RequestLike) => Promise<Response>;

function isIpLiteral(hostname: string): boolean {
  // WHATWG URL parsing normalises every IPv4 form to dotted decimal.
  return hostname.startsWith("[") || /^\d{1,3}(\.\d{1,3}){3}$/.test(hostname);
}

function hostKey(key: string): string {
  const k = key.trim().toLowerCase();
  let parsed: URL | null = null;
  try {
    parsed = new URL(`https://${k}/`);
  } catch {
    parsed = null;
  }
  if (k === "" || parsed === null || parsed.host !== k.replace(/:443$/, "") || /[/?#@]/.test(k)) {
    throw new Error(`outbound host map: ${JSON.stringify(key)} is not a host (hostname or hostname:port)`);
  }
  if (isIpLiteral(parsed.hostname)) {
    throw new Error(`outbound host map: ${JSON.stringify(key)} is an IP literal; map a host name`);
  }
  return parsed.host;
}

function defaultOnRefuse(refusal: OutboundRefusal): void {
  console.error(JSON.stringify({ event: OUTBOUND_REFUSED_ERROR, ...refusal }));
}

function refused(host: string): Response {
  return new Response(JSON.stringify({ error: OUTBOUND_REFUSED_ERROR, host }), {
    status: OUTBOUND_REFUSED_STATUS,
    headers: { "content-type": "application/json" },
  });
}

async function toRequest(input: Request | RequestLike): Promise<Request> {
  if (input instanceof Request) return input;
  const method = input.method.toUpperCase();
  const body = method === "GET" || method === "HEAD" ? null : await input.arrayBuffer();
  return new Request(input.url, {
    method,
    headers: new Headers([...input.headers]),
    body: body === null || body.byteLength === 0 ? null : body,
    redirect: "manual",
  });
}

export function createOutboundRouter(options: OutboundRouterOptions): OutboundRouter {
  const entries = options.hosts instanceof Map ? [...options.hosts] : Object.entries(options.hosts);
  const hosts = new Map<string, OutboundTarget>(entries.map(([k, v]) => [hostKey(k), v]));
  const caller = options.caller ?? "app";
  const onRefuse = options.onRefuse ?? defaultOnRefuse;

  return async (input) => {
    let url: URL;
    try {
      url = new URL(input.url);
    } catch {
      onRefuse({ host: "", method: input.method.toUpperCase(), url: input.url, reason: "invalid_request" });
      return refused("");
    }
    const host = url.host.toLowerCase();
    const refuse = (reason: OutboundRefusalReason): Response => {
      onRefuse({ host, method: input.method.toUpperCase(), url: url.href, reason });
      return refused(host);
    };
    if (isIpLiteral(url.hostname)) return refuse("ip_literal");
    const secure = url.protocol === "https:" || (url.protocol === "http:" && isLoopbackHost(url.hostname));
    if (!secure) return refuse("insecure_scheme");
    const target = hosts.get(host);
    if (target === undefined) return refuse("unknown_host");

    let request: Request;
    try {
      request = await toRequest(input);
    } catch {
      return refuse("invalid_request");
    }
    const context: HandleContext = { caller, allowControl: false };
    return typeof target === "function" ? target(request, context) : target.handle(request, context);
  };
}

/**
 * The router in the shape Miniflare's `outboundService` (workerd's
 * `globalOutbound`) takes: `(request, mf) => Response`. Set it on every
 * worker in the Miniflare config, or that worker's fetches go to the network.
 *
 * Miniflare types the result as its own bundled `Response` class. It wraps a
 * foreign one at run time, but a typed config needs its class: pass
 * `(r) => new Response(r.body, r)` with Miniflare's `Response` as `wrap`.
 */
export function miniflareOutboundService(router: OutboundRouter): (request: RequestLike, mf: unknown) => Promise<Response>;
export function miniflareOutboundService<R>(
  router: OutboundRouter,
  wrap: (response: Response) => R,
): (request: RequestLike, mf: unknown) => Promise<R>;
export function miniflareOutboundService<R>(
  router: OutboundRouter,
  wrap?: (response: Response) => R,
): (request: RequestLike, mf: unknown) => Promise<R | Response> {
  return async (request) => {
    const response = await router(request);
    return wrap === undefined ? response : wrap(response);
  };
}
