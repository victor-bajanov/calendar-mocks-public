/**
 * Data-plane routing: (host, method, path pattern) to a module's handler.
 *
 * Strict by design (fidelity rule): an endpoint no module registered, a
 * query parameter the matched route didn't declare, and a significant
 * request header (one that changes what the provider does: `Prefer`,
 * `If-Match`, `Range`...) the route didn't declare, all resolve to
 * "unimplemented", which the fake answers with `501 fake_unimplemented`. A
 * fake that silently answers what it doesn't model gives false confidence.
 * Ordinary headers (user agent, accept, authorization) are never checked.
 *
 * Patterns are absolute paths of literal segments and `:name` parameters.
 * Each parameter matches one non-empty segment and is percent-decoded on its
 * own, so an encoded `/` stays inside the parameter. Where two patterns match
 * a path, the one with a literal segment at the first point of difference
 * wins (`/events/delta` beats `/events/:id`), whatever the registration
 * order. Two routes with the same method, host and pattern shape can't both
 * be registered, so modules can't shadow each other silently.
 */

import type { UnimplementedDetail } from "./errors.ts";

/** What a data-plane handler gets for one request. */
export interface RouteContext {
  request: Request;
  url: URL;
  /** Decoded path parameters. */
  params: Record<string, string>;
  /** Who made the request (e.g. "app", "tester"), from the handle context. */
  caller: string;
  module: string;
  route: string;
  /**
   * Turns an upstream URL into the one to hand back to this caller (a page
   * link, a delta link, a resource location). Identity by default; when the
   * request arrived with a link base (served on the fake's own origin, upstream
   * hosts under `/<host>/...`), `https://host/path?q` becomes
   * `<linkBase>/host/path?q`. Always build links in responses through this.
   */
  link: (upstreamUrl: string) => string;
}

export type RouteHandler = (ctx: RouteContext) => Response | Promise<Response>;

export interface RouteDefinition {
  /** Unique within the module; the journal records `<module>/<name>`. */
  name: string;
  method: string;
  /** Upstream hostname(s), e.g. "www.googleapis.com". */
  host: string | readonly string[];
  /** Absolute path pattern, e.g. "/calendar/v3/calendars/:calendarId/events". */
  path: string;
  /** Query parameter names the route models. Any other is a 501. */
  query?: readonly string[];
  /** Significant request headers the route models. Any other present is a 501. */
  headers?: readonly string[];
  handler: RouteHandler;
}

export interface RouteInfo {
  module: string;
  name: string;
  method: string;
  hosts: string[];
  path: string;
  query: string[];
  headers: string[];
}

/**
 * Request headers that change what a provider does, so a route must declare
 * them to be sent one. Modules add their own with `addSignificantHeader`.
 */
export const SIGNIFICANT_HEADERS: readonly string[] = ["prefer", "if-match", "if-none-match", "x-http-method-override", "range"];

type Segment = { literal: string } | { param: string };

interface CompiledRoute {
  module: string;
  def: RouteDefinition;
  method: string;
  hosts: string[];
  segments: Segment[];
  query: Set<string>;
  headers: Set<string>;
}

export type Resolution =
  | { kind: "match"; module: string; route: RouteDefinition; params: Record<string, string> }
  | { kind: "unimplemented"; detail: UnimplementedDetail };

function compile(pattern: string): Segment[] {
  if (!pattern.startsWith("/") || /[?#]/.test(pattern)) {
    throw new Error(`invalid route pattern ${JSON.stringify(pattern)}`);
  }
  const seen = new Set<string>();
  return pattern
    .slice(1)
    .split("/")
    .map((seg) => {
      if (!seg.startsWith(":")) return { literal: seg };
      const name = seg.slice(1);
      if (!/^[A-Za-z_][A-Za-z0-9_]*$/.test(name) || seen.has(name)) {
        throw new Error(`invalid route pattern ${JSON.stringify(pattern)}: bad parameter ${JSON.stringify(seg)}`);
      }
      seen.add(name);
      return { param: name };
    });
}

/** The pattern with parameter names erased: two routes with one shape clash. */
function shape(segments: Segment[]): string {
  return segments.map((s) => ("literal" in s ? s.literal : ":")).join("/");
}

function matchSegments(segments: Segment[], parts: string[]): Record<string, string> | null {
  if (segments.length !== parts.length) return null;
  const params: Record<string, string> = {};
  for (let i = 0; i < segments.length; i++) {
    const seg = segments[i]!;
    const part = parts[i]!;
    if ("literal" in seg) {
      if (seg.literal !== part) return null;
    } else {
      if (part === "") return null;
      try {
        params[seg.param] = decodeURIComponent(part);
      } catch {
        return null;
      }
    }
  }
  return params;
}

/** Negative when `a` is more specific than `b`. */
function bySpecificity(a: CompiledRoute, b: CompiledRoute): number {
  for (let i = 0; i < a.segments.length; i++) {
    const la = "literal" in a.segments[i]! ? 0 : 1;
    const lb = "literal" in b.segments[i]! ? 0 : 1;
    if (la !== lb) return la - lb;
  }
  return 0;
}

/** `link` for a request, given the context's link base (if any). */
export function linkBuilder(linkBase: string | undefined): (upstreamUrl: string) => string {
  return (upstreamUrl) => {
    if (!/^[a-z][a-z0-9+.-]*:\/\//i.test(upstreamUrl)) throw new Error(`link needs an absolute URL, got ${upstreamUrl}`);
    if (linkBase === undefined) return upstreamUrl;
    const u = new URL(upstreamUrl);
    return `${linkBase.replace(/\/+$/, "")}/${u.host}${u.pathname}${u.search}${u.hash}`;
  };
}

export class Router {
  readonly #routes: CompiledRoute[] = [];
  readonly #significant = new Set(SIGNIFICANT_HEADERS);

  /** Makes `name` a header routes must declare to receive. */
  addSignificantHeader(name: string): void {
    this.#significant.add(name.toLowerCase());
  }

  add(module: string, def: RouteDefinition): void {
    const segments = compile(def.path);
    const method = def.method.toUpperCase();
    const hosts = (typeof def.host === "string" ? [def.host] : [...def.host]).map((h) => h.toLowerCase());
    if (this.#routes.some((r) => r.module === module && r.def.name === def.name)) {
      throw new Error(`route ${module}/${def.name} is already registered`);
    }
    for (const r of this.#routes) {
      const host = hosts.find((h) => r.hosts.includes(h));
      if (r.method === method && host !== undefined && shape(r.segments) === shape(segments)) {
        throw new Error(
          `route ${method} ${host}${def.path} (${module}/${def.name}) is already registered by ${r.module} as ${r.def.name}`,
        );
      }
    }
    this.#routes.push({
      module,
      def,
      method,
      hosts,
      segments,
      query: new Set(def.query ?? []),
      headers: new Set((def.headers ?? []).map((h) => h.toLowerCase())),
    });
  }

  resolve(method: string, url: URL, headers: Headers = new Headers()): Resolution {
    const host = url.hostname.toLowerCase();
    const upper = method.toUpperCase();
    const parts = url.pathname.slice(1).split("/");
    const candidates = this.#routes
      .filter((r) => r.method === upper && r.hosts.includes(host))
      .map((r) => ({ r, params: matchSegments(r.segments, parts) }))
      .filter((c): c is { r: CompiledRoute; params: Record<string, string> } => c.params !== null)
      .sort((a, b) => bySpecificity(a.r, b.r));
    const best = candidates[0];
    const where = { method: upper, host, path: url.pathname };
    if (!best) {
      return {
        kind: "unimplemented",
        detail: { kind: "endpoint", ...where, what: `endpoint ${upper} ${host}${url.pathname}` },
      };
    }
    const routeId = `${best.r.module}/${best.r.def.name}`;
    for (const name of new Set(url.searchParams.keys())) {
      if (!best.r.query.has(name)) {
        return {
          kind: "unimplemented",
          detail: {
            kind: "query_parameter",
            ...where,
            route: routeId,
            parameter: name,
            what: `query parameter ${JSON.stringify(name)} on ${upper} ${host}${best.r.def.path}`,
          },
        };
      }
    }
    for (const [name] of headers) {
      if (this.#significant.has(name) && !best.r.headers.has(name)) {
        return {
          kind: "unimplemented",
          detail: {
            kind: "header",
            ...where,
            route: routeId,
            header: name,
            what: `header ${JSON.stringify(name)} on ${upper} ${host}${best.r.def.path}`,
          },
        };
      }
    }
    return { kind: "match", module: best.r.module, route: best.r.def, params: best.params };
  }

  list(): RouteInfo[] {
    return this.#routes.map((r) => ({
      module: r.module,
      name: r.def.name,
      method: r.method,
      hosts: [...r.hosts],
      path: r.def.path,
      query: [...r.query],
      headers: [...r.headers],
    }));
  }
}
