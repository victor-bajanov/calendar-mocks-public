import { describe, expect, it } from "vitest";
import { Router, type RouteDefinition } from "../../src/core/router.ts";

const ok = () => new Response("ok");

function route(over: Partial<RouteDefinition> & Pick<RouteDefinition, "path">): RouteDefinition {
  return { name: over.name ?? over.path, method: "GET", host: "api.example.test", handler: ok, ...over };
}

function resolve(router: Router, method: string, url: string, headers?: Record<string, string>) {
  return router.resolve(method, new URL(url), new Headers(headers));
}

describe("Router", () => {
  it("matches host, method and path, decoding each parameter", () => {
    const router = new Router();
    router.add("mod", route({ name: "events.get", path: "/v3/calendars/:calendarId/events/:eventId" }));
    const r = resolve(router, "GET", "https://api.example.test/v3/calendars/a%40example.test/events/e%2F1");
    expect(r).toMatchObject({
      kind: "match",
      module: "mod",
      route: { name: "events.get" },
      params: { calendarId: "a@example.test", eventId: "e/1" },
    });
  });

  it("matches the host case-insensitively and ignores the port", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x" }));
    expect(resolve(router, "GET", "http://API.Example.test:8443/x").kind).toBe("match");
  });

  it("registers one route on several hosts", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x", host: ["a.example.test", "b.example.test"] }));
    expect(resolve(router, "GET", "https://a.example.test/x").kind).toBe("match");
    expect(resolve(router, "GET", "https://b.example.test/x").kind).toBe("match");
  });

  it("prefers a literal segment over a parameter, whatever the registration order", () => {
    const router = new Router();
    router.add("mod", route({ name: "get", path: "/events/:eventId" }));
    router.add("mod", route({ name: "delta", path: "/events/delta" }));
    expect(resolve(router, "GET", "https://api.example.test/events/delta")).toMatchObject({ route: { name: "delta" } });
    expect(resolve(router, "GET", "https://api.example.test/events/abc")).toMatchObject({ route: { name: "get" } });
  });

  it("matches methods case-insensitively", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x", method: "patch" }));
    expect(resolve(router, "PATCH", "https://api.example.test/x").kind).toBe("match");
  });

  it("doesn't match an empty parameter segment", () => {
    const router = new Router();
    router.add("mod", route({ path: "/events/:id" }));
    expect(resolve(router, "GET", "https://api.example.test/events/").kind).toBe("unimplemented");
  });

  it("calls an unknown host, path or method an unimplemented endpoint", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x" }));
    for (const [method, url] of [
      ["GET", "https://other.example.test/x"],
      ["GET", "https://api.example.test/y"],
      ["DELETE", "https://api.example.test/x"],
    ] as const) {
      const r = resolve(router, method, url);
      expect(r).toMatchObject({ kind: "unimplemented", detail: { kind: "endpoint", method } });
      if (r.kind === "unimplemented") expect(r.detail.what).toContain(method);
    }
  });

  it("refuses a query parameter the route doesn't declare, naming it", () => {
    const router = new Router();
    router.add("mod", route({ name: "list", path: "/events", query: ["timeMin", "timeMax"] }));
    expect(resolve(router, "GET", "https://api.example.test/events?timeMin=a&timeMax=b").kind).toBe("match");
    const r = resolve(router, "GET", "https://api.example.test/events?timeMin=a&q=hello");
    expect(r).toMatchObject({
      kind: "unimplemented",
      detail: { kind: "query_parameter", parameter: "q", route: "mod/list" },
    });
  });

  it("refuses every query parameter on a route that declares none", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x" }));
    expect(resolve(router, "GET", "https://api.example.test/x?anything=1")).toMatchObject({
      detail: { kind: "query_parameter", parameter: "anything" },
    });
  });

  it("ignores ordinary headers a client sends", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x" }));
    const r = resolve(router, "GET", "https://api.example.test/x", {
      "user-agent": "client/1",
      accept: "application/json",
      authorization: "Bearer t",
      "x-custom": "1",
    });
    expect(r.kind).toBe("match");
  });

  it.each(["Prefer", "If-Match", "If-None-Match", "X-HTTP-Method-Override", "Range"])(
    "refuses the significant header %s on a route that doesn't model it",
    (header) => {
      const router = new Router();
      router.add("mod", route({ name: "x", path: "/x" }));
      expect(resolve(router, "GET", "https://api.example.test/x", { [header]: "v" })).toMatchObject({
        kind: "unimplemented",
        detail: { kind: "header", header: header.toLowerCase(), route: "mod/x" },
      });
    },
  );

  it("accepts a significant header the route declares, case-insensitively", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x", headers: ["prefer", "If-Match"] }));
    expect(resolve(router, "GET", "https://api.example.test/x", { Prefer: "a", "if-match": "*" }).kind).toBe("match");
  });

  it("lets a module add a significant header of its own", () => {
    const router = new Router();
    router.add("mod", route({ path: "/x" }));
    router.addSignificantHeader("X-Strict-Mode");
    expect(resolve(router, "GET", "https://api.example.test/x", { "x-strict-mode": "1" })).toMatchObject({
      detail: { kind: "header", header: "x-strict-mode" },
    });
  });

  it("refuses a route that would shadow another, even across modules", () => {
    const router = new Router();
    router.add("google", route({ path: "/events/:eventId" }));
    expect(() => router.add("microsoft", route({ path: "/events/:id" }))).toThrow(
      /GET api\.example\.test\/events\/:id .*already registered by google/,
    );
    // Same pattern, other method or host: fine.
    router.add("microsoft", route({ name: "delete", path: "/events/:id", method: "DELETE" }));
    router.add("microsoft", route({ name: "other", path: "/events/:id", host: "other.example.test" }));
  });

  it("refuses a route name used twice in one module", () => {
    const router = new Router();
    router.add("mod", route({ name: "same", path: "/a" }));
    expect(() => router.add("mod", route({ name: "same", path: "/b" }))).toThrow(/mod\/same/);
    router.add("other", route({ name: "same", path: "/c" }));
  });

  it("refuses a malformed pattern", () => {
    const router = new Router();
    expect(() => router.add("mod", route({ path: "no-slash" }))).toThrow(/pattern/);
    expect(() => router.add("mod", route({ path: "/a/:" }))).toThrow(/pattern/);
    expect(() => router.add("mod", route({ path: "/a/:x/:x" }))).toThrow(/pattern/);
    expect(() => router.add("mod", route({ path: "/a?b=1" }))).toThrow(/pattern/);
  });

  it("lists its routes for diagnostics", () => {
    const router = new Router();
    router.add("mod", route({ name: "a", path: "/a", query: ["x"] }));
    expect(router.list()).toEqual([
      { module: "mod", name: "a", method: "GET", hosts: ["api.example.test"], path: "/a", query: ["x"], headers: [] },
    ]);
  });
});
