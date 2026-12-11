import { afterEach, describe, expect, expectTypeOf, it, vi } from "vitest";
import {
  createFake,
  createOutboundRouter,
  defineModule,
  json,
  miniflareOutboundService,
  OUTBOUND_REFUSED_ERROR,
  OUTBOUND_REFUSED_STATUS,
  type HandleContext,
  type OutboundRefusal,
} from "../../src/index.ts";

const echo = defineModule({
  name: "echo",
  setup(ctx) {
    ctx.route({
      name: "echo.post",
      method: "POST",
      host: "api.example.test",
      path: "/v1/echo",
      handler: async ({ request, caller }) =>
        json({ caller, body: await request.text(), header: request.headers.get("x-thing") }),
    });
    ctx.route({
      name: "echo.redirect",
      method: "GET",
      host: "api.example.test",
      path: "/v1/moved",
      handler: () => new Response(null, { status: 302, headers: { location: "https://other.example.test/v1/here" } }),
    });
    ctx.route({
      name: "echo.other",
      method: "GET",
      host: "other.example.test",
      path: "/v1/here",
      handler: ({ caller }) => json({ here: true, caller }),
    });
  },
});

function setup(onRefuse?: (r: OutboundRefusal) => void) {
  const fake = createFake({ modules: [echo] });
  const refusals: OutboundRefusal[] = [];
  const router = createOutboundRouter({
    hosts: { "api.example.test": fake, "other.example.test": fake },
    onRefuse: onRefuse ?? ((r) => void refusals.push(r)),
  });
  return { fake, router, refusals };
}

async function expectRefused(res: Response, host: string): Promise<void> {
  expect(res.status).toBe(OUTBOUND_REFUSED_STATUS);
  expect(res.headers.get("content-type")).toMatch(/^application\/json/);
  const body = (await res.json()) as { error: string; host: string };
  expect(body.error).toBe("local_e2e_outbound_refused");
  expect(body.host).toBe(host);
}

afterEach(() => {
  vi.restoreAllMocks();
});

describe("createOutboundRouter", () => {
  it("names the refusal 599 local_e2e_outbound_refused", () => {
    expect(OUTBOUND_REFUSED_STATUS).toBe(599);
    expect(OUTBOUND_REFUSED_ERROR).toBe("local_e2e_outbound_refused");
  });

  it("hands a mapped https host to its fake, as caller app, body and headers intact", async () => {
    const { router, fake, refusals } = setup();
    const res = await router(
      new Request("https://api.example.test/v1/echo", { method: "POST", body: "hello", headers: { "x-thing": "1" } }),
    );
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({ caller: "app", body: "hello", header: "1" });
    expect(refusals).toEqual([]);
    expect(fake.journal.query({ direction: "inbound" })).toHaveLength(1);
  });

  it("takes the caller label from its options", async () => {
    const fake = createFake({ modules: [echo] });
    const router = createOutboundRouter({ hosts: new Map([["api.example.test", fake]]), caller: "worker" });
    const res = await router(new Request("https://api.example.test/v1/echo", { method: "POST", body: "x" }));
    expect(((await res.json()) as { caller: string }).caller).toBe("worker");
  });

  it("matches the host case-insensitively", async () => {
    const { router } = setup();
    const res = await router(new Request("https://API.Example.TEST/v1/echo", { method: "POST", body: "x" }));
    expect(res.status).toBe(200);
  });

  it("refuses an unknown host with 599, reporting it to onRefuse", async () => {
    const { router, refusals } = setup();
    await expectRefused(await router(new Request("https://unknown.example.net/x?a=1")), "unknown.example.net");
    expect(refusals).toEqual([
      { host: "unknown.example.net", method: "GET", url: "https://unknown.example.net/x?a=1", reason: "unknown_host" },
    ]);
  });

  it("refuses IPv4 and IPv6 literals, loopback included", async () => {
    const { router, refusals } = setup();
    await expectRefused(await router(new Request("https://127.0.0.1/x")), "127.0.0.1");
    await expectRefused(await router(new Request("https://[::1]/x")), "[::1]");
    await expectRefused(await router(new Request("https://93.184.215.14/x")), "93.184.215.14");
    // WHATWG normalises a hex IPv4 host into the dotted literal.
    await expectRefused(await router(new Request("https://0x7f.1/x")), "127.0.0.1");
    expect(refusals.map((r) => r.reason)).toEqual(["ip_literal", "ip_literal", "ip_literal", "ip_literal"]);
  });

  it("refuses plain http to a mapped non-loopback host", async () => {
    const { router, refusals } = setup();
    await expectRefused(
      await router(new Request("http://api.example.test/v1/echo", { method: "POST", body: "x" })),
      "api.example.test",
    );
    expect(refusals[0]!.reason).toBe("insecure_scheme");
  });

  it("allows plain http only to a mapped loopback name", async () => {
    const seen: string[] = [];
    const router = createOutboundRouter({
      hosts: { "localhost:9000": async (req) => (seen.push(req.url), new Response("ok")) },
      onRefuse: () => {},
    });
    expect((await router(new Request("http://localhost:9000/hook"))).status).toBe(200);
    expect(seen).toEqual(["http://localhost:9000/hook"]);
    // Not mapped without its port.
    expect((await router(new Request("http://localhost/hook"))).status).toBe(OUTBOUND_REFUSED_STATUS);
  });

  it("refuses other schemes", async () => {
    const { router, refusals } = setup();
    await expectRefused(await router(new Request("ftp://api.example.test/x")), "api.example.test");
    expect(refusals[0]!.reason).toBe("insecure_scheme");
  });

  it("refuses a mapped host on a non-default port", async () => {
    const { router, refusals } = setup();
    await expectRefused(await router(new Request("https://api.example.test:8443/v1/echo")), "api.example.test:8443");
    expect(refusals[0]!.reason).toBe("unknown_host");
  });

  it("never follows a redirect: the 302 goes back to the caller, one fake call", async () => {
    const { router, fake } = setup();
    const res = await router(new Request("https://api.example.test/v1/moved"));
    expect(res.status).toBe(302);
    expect(res.headers.get("location")).toBe("https://other.example.test/v1/here");
    expect(fake.journal.query({ direction: "inbound" })).toHaveLength(1);
  });

  it("never calls the real network, even when refusing", async () => {
    const spy = vi.spyOn(globalThis, "fetch").mockRejectedValue(new Error("network"));
    const { router } = setup();
    await router(new Request("https://unknown.example.net/"));
    await router(new Request("https://api.example.test/v1/moved"));
    expect(spy).not.toHaveBeenCalled();
  });

  it("never grants the control plane, whatever the URL", async () => {
    const seen: HandleContext[] = [];
    const fake = createFake();
    const router = createOutboundRouter({
      hosts: {
        "api.example.test": fake,
        "fn.example.test": async (_req, ctx) => (seen.push(ctx), new Response("ok")),
      },
      onRefuse: () => {},
    });
    const res = await router(new Request("https://api.example.test/__fake/state"));
    expect(res.status).toBe(403);
    expect(((await res.json()) as { error: string }).error).toBe("fake_control_forbidden");
    await router(new Request("https://fn.example.test/x"));
    expect(seen).toEqual([{ caller: "app", allowControl: false }]);
  });

  it("logs a refusal as one JSON line on stderr by default", async () => {
    const err = vi.spyOn(console, "error").mockImplementation(() => {});
    const router = createOutboundRouter({ hosts: {} });
    await router(new Request("https://unknown.example.net/x"));
    expect(err).toHaveBeenCalledTimes(1);
    expect(JSON.parse(err.mock.calls[0]![0] as string)).toEqual({
      event: "local_e2e_outbound_refused",
      host: "unknown.example.net",
      method: "GET",
      url: "https://unknown.example.net/x",
      reason: "unknown_host",
    });
  });

  it("rejects a host map key that is an IP literal, a URL or empty", () => {
    for (const key of ["127.0.0.1", "[::1]", "https://api.example.test", "api.example.test/x", ""]) {
      expect(() => createOutboundRouter({ hosts: { [key]: createFake() } }), key).toThrow(/host/);
    }
  });
  it("refuses a request it can't rebuild (credentials in the URL, CONNECT, TRACE) as invalid_request", async () => {
    const { router, refusals } = setup();
    const like = (url: string, method: string) => ({
      url,
      method,
      headers: new Headers(),
      arrayBuffer: async () => new ArrayBuffer(0),
    });
    await expectRefused(await router(like("https://user@api.example.test/v1/echo", "POST")), "api.example.test");
    await expectRefused(await router(like("https://api.example.test/v1/echo", "CONNECT")), "api.example.test");
    await expectRefused(await router(like("https://api.example.test/v1/echo", "TRACE")), "api.example.test");
    await expectRefused(await router(like("not a url", "GET")), "");
    expect(refusals.map((r) => r.reason)).toEqual(["invalid_request", "invalid_request", "invalid_request", "invalid_request"]);
  });
});

describe("miniflareOutboundService", () => {
  it("accepts a Request from another realm (duck-typed) and answers a standard Response", async () => {
    const { router } = setup();
    const service = miniflareOutboundService(router);
    // What Miniflare hands over is its own bundled undici Request: same shape,
    // different class. A plain object with that shape stands in for it.
    const foreign = {
      url: "https://api.example.test/v1/echo",
      method: "POST",
      headers: new Headers({ "x-thing": "7" }),
      redirect: "manual",
      arrayBuffer: async () => new TextEncoder().encode("from-mf").buffer,
    };
    const res = await service(foreign, {});
    expect(res).toBeInstanceOf(Response);
    expect(await res.json()).toEqual({ caller: "app", body: "from-mf", header: "7" });
  });

  it("refuses through the same router", async () => {
    const { router, refusals } = setup();
    const service = miniflareOutboundService(router);
    const res = await service(
      { url: "https://nope.example.net/", method: "GET", headers: new Headers(), arrayBuffer: async () => new ArrayBuffer(0) },
      {},
    );
    expect(res.status).toBe(OUTBOUND_REFUSED_STATUS);
    expect(refusals).toHaveLength(1);
  });
});

describe("miniflareOutboundService types", () => {
  // Miniflare's own Response and Request (its bundled undici), modelled by
  // shape: its outboundService wants `(request, mf) => Awaitable<its Response>`.
  const kWebSocket = Symbol("kWebSocket");
  class HostResponse extends Response {
    [kWebSocket] = null;
    get webSocket(): null {
      return null;
    }
  }
  interface HostRequest {
    url: string;
    method: string;
    headers: Headers;
    redirect: string;
    arrayBuffer(): Promise<ArrayBuffer>;
    cf: unknown;
  }
  type HostOutboundService = (request: HostRequest, mf: { dispose(): Promise<void> }) => HostResponse | Promise<HostResponse>;

  it("answers the host's Response class when given its wrapper, so a typed config compiles", async () => {
    const { router } = setup();
    const service: HostOutboundService = miniflareOutboundService(router, (r) => new HostResponse(r.body, r));
    const res = await service(
      { url: "https://nope.example.net/", method: "GET", headers: new Headers(), redirect: "manual", cf: {}, arrayBuffer: async () => new ArrayBuffer(0) },
      { dispose: async () => {} },
    );
    expect(res).toBeInstanceOf(HostResponse);
    expect(res.status).toBe(OUTBOUND_REFUSED_STATUS);
  });

  it("answers a standard Response without a wrapper", () => {
    const { router } = setup();
    expectTypeOf(miniflareOutboundService(router)).returns.resolves.toEqualTypeOf<Response>();
  });
});
