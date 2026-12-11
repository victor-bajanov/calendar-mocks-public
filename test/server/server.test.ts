import { request as httpRequest } from "node:http";
import { afterEach, describe, expect, it } from "vitest";
import { createFake, defineModule, json, serve, type FakeServer } from "../../src/index.ts";

const api = defineModule({
  name: "api",
  setup(ctx) {
    ctx.route({
      name: "api.echo",
      method: "POST",
      host: "api.example.test",
      path: "/v1/echo/:id",
      query: ["q"],
      handler: async ({ request, url, params, caller }) =>
        json({
          caller,
          url: url.href,
          id: params.id,
          q: url.searchParams.get("q"),
          body: await request.text(),
          header: request.headers.get("x-thing"),
        }),
    });
    ctx.route({
      name: "api.page",
      method: "GET",
      host: "api.example.test",
      path: "/v1/page",
      handler: ({ link }) => json({ next: link("https://api.example.test/v1/page?pageToken=2") }),
    });
    ctx.route({
      name: "api.cookies",
      method: "GET",
      host: "login.example.test",
      path: "/authorize",
      handler: () => {
        const h = new Headers({ location: "https://app.example.test/cb?code=1" });
        h.append("set-cookie", "a=1");
        h.append("set-cookie", "b=2");
        return new Response(null, { status: 302, headers: h });
      },
    });
  },
});

let server: FakeServer | undefined;

afterEach(async () => {
  await server?.close();
  server = undefined;
});

/** A raw request, so the test controls the Host header. */
function raw(
  url: string,
  init: { method?: string; headers?: Record<string, string>; body?: string } = {},
): Promise<{ status: number; headers: Record<string, string | string[] | undefined>; body: string }> {
  return new Promise((resolve, reject) => {
    const req = httpRequest(url, { method: init.method ?? "GET", headers: init.headers }, (res) => {
      const chunks: Buffer[] = [];
      res.on("data", (c: Buffer) => chunks.push(c));
      res.on("end", () => resolve({ status: res.statusCode!, headers: res.headers, body: Buffer.concat(chunks).toString() }));
    });
    req.on("error", reject);
    req.end(init.body);
  });
}

describe("serve", () => {
  it("listens on loopback on an ephemeral port and reports its origin", async () => {
    server = await serve({ port: 0, fake: createFake() });
    expect(server.host).toBe("127.0.0.1");
    expect(server.port).toBeGreaterThan(0);
    expect(server.origin).toBe(`http://127.0.0.1:${server.port}`);
  });

  it("refuses to bind a non-loopback address", async () => {
    for (const host of ["0.0.0.0", "::", "192.0.2.1", "example.test"]) {
      await expect(serve({ port: 0, host, fake: createFake() }), host).rejects.toThrow(/loopback/);
    }
  });

  it("serves an upstream host under /<host>/<path>, as caller tester, with query, body and headers", async () => {
    const fake = createFake({ modules: [api] });
    server = await serve({ port: 0, fake });
    const res = await fetch(`${server.origin}/api.example.test/v1/echo/a%20b?q=1`, {
      method: "POST",
      body: "hello",
      headers: { "x-thing": "7" },
    });
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({
      caller: "tester",
      url: "https://api.example.test/v1/echo/a%20b?q=1",
      id: "a b",
      q: "1",
      body: "hello",
      header: "7",
    });
    const [entry] = fake.journal.query({ direction: "inbound" });
    expect(entry!.host).toBe("api.example.test");
  });

  it("points emitted links at its own origin", async () => {
    server = await serve({ port: 0, fake: createFake({ modules: [api] }) });
    const res = await fetch(`${server.origin}/api.example.test/v1/page`);
    expect(await res.json()).toEqual({ next: `${server.origin}/api.example.test/v1/page?pageToken=2` });
  });

  it("passes the fake's status and every set-cookie through, without following redirects", async () => {
    server = await serve({ port: 0, fake: createFake({ modules: [api] }) });
    const res = await raw(`${server.origin}/login.example.test/authorize`);
    expect(res.status).toBe(302);
    expect(res.headers.location).toBe("https://app.example.test/cb?code=1");
    expect(res.headers["set-cookie"]).toEqual(["a=1", "b=2"]);
  });

  it("answers an unknown endpoint with the fake's 501", async () => {
    server = await serve({ port: 0, fake: createFake() });
    const res = await fetch(`${server.origin}/api.example.test/nothing`);
    expect(res.status).toBe(501);
    expect(((await res.json()) as { error: string }).error).toBe("fake_unimplemented");
  });

  it("answers a path with no upstream host with 404", async () => {
    server = await serve({ port: 0, fake: createFake() });
    for (const path of ["/", "/not a host/x", "/%2F/x"]) {
      const res = await raw(`${server.origin}${path.replace(/ /g, "%20")}`);
      expect(res.status, path).toBe(404);
      expect(JSON.parse(res.body).error, path).toBe("fake_no_upstream_host");
    }
  });

  it("serves the control plane on /__fake with control granted", async () => {
    server = await serve({ port: 0, fake: createFake() });
    const res = await fetch(`${server.origin}/__fake/clock`);
    expect(res.status).toBe(200);
    const reset = await fetch(`${server.origin}/__fake/reset`, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: "{}",
    });
    expect(reset.status).toBe(200);
  });

  it("refuses control under a non-loopback Host header (DNS rebinding)", async () => {
    server = await serve({ port: 0, fake: createFake() });
    const res = await raw(`${server.origin}/__fake/clock`, { headers: { host: `rebind.example.test:${server.port}` } });
    expect(res.status).toBe(403);
    expect(JSON.parse(res.body).error).toBe("fake_control_loopback_only");
  });

  it("never grants control through an upstream host prefix", async () => {
    server = await serve({ port: 0, fake: createFake() });
    const res = await fetch(`${server.origin}/api.example.test/__fake/state`);
    expect(res.status).toBe(403);
    expect(((await res.json()) as { error: string }).error).toBe("fake_control_forbidden");
  });

  it("answers HEAD without a body", async () => {
    server = await serve({ port: 0, fake: createFake() });
    const res = await raw(`${server.origin}/__fake/clock`, { method: "HEAD" });
    expect(res.body).toBe("");
  });

  it("closes, freeing the port", async () => {
    const s = await serve({ port: 0, fake: createFake() });
    await s.close();
    await expect(fetch(`${s.origin}/__fake/clock`)).rejects.toThrow();
  });
});
