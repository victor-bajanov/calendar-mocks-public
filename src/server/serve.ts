/**
 * The standalone server: the fake on a loopback port, for clients that can't
 * call it in-process (another language's test runner, a browser).
 *
 * - Upstream hosts live under a path prefix of the server's own origin:
 *   `http://127.0.0.1:<port>/<host><path>` is `https://<host><path>`. Links
 *   the fake hands back point at the same origin (`linkBase`), so a client
 *   that follows them stays on the server.
 * - `/__fake/*` is the control plane, granted here with the socket's real
 *   peer address. The fake itself still checks that the peer and the `Host`
 *   header are loopback, which keeps out DNS-rebinding pages.
 * - It binds loopback only and refuses any other address.
 */

import { createServer, type IncomingMessage, type ServerResponse } from "node:http";
import type { AddressInfo } from "node:net";
import { isLoopbackHost } from "../core/control.ts";
import type { HandleContext } from "../core/fake.ts";

export interface ServeTarget {
  handle(request: Request, context?: HandleContext): Promise<Response>;
}

export interface ServeOptions {
  fake: ServeTarget;
  /** Default 0: an ephemeral port (read it back from `port`). */
  port?: number;
  /** A loopback address or `localhost`. Default "127.0.0.1". */
  host?: string;
  /** The journal's caller label for data-plane requests. Default "tester". */
  caller?: string;
}

export interface FakeServer {
  host: string;
  port: number;
  /** e.g. "http://127.0.0.1:40123". */
  origin: string;
  close(): Promise<void>;
}

/** Headers that describe this hop, not the request. */
const HOP_HEADERS = new Set(["host", "connection", "keep-alive", "transfer-encoding", "content-length", "upgrade"]);
const HOST_SEGMENT = /^[a-z0-9]([a-z0-9-]*[a-z0-9])?(\.[a-z0-9]([a-z0-9-]*[a-z0-9])?)*(:\d{1,5})?$/i;

function jsonResponse(status: number, body: unknown): Response {
  return new Response(JSON.stringify(body), { status, headers: { "content-type": "application/json" } });
}

async function readBody(req: IncomingMessage): Promise<Buffer | null> {
  const method = (req.method ?? "GET").toUpperCase();
  if (method === "GET" || method === "HEAD") return null;
  const chunks: Buffer[] = [];
  for await (const chunk of req) chunks.push(chunk as Buffer);
  return chunks.length === 0 ? null : Buffer.concat(chunks);
}

function requestHeaders(req: IncomingMessage): Headers {
  const headers = new Headers();
  for (let i = 0; i + 1 < req.rawHeaders.length; i += 2) {
    const name = req.rawHeaders[i]!;
    if (!HOP_HEADERS.has(name.toLowerCase())) headers.append(name, req.rawHeaders[i + 1]!);
  }
  return headers;
}

async function writeResponse(res: ServerResponse, response: Response, head: boolean): Promise<void> {
  const out: Record<string, string | string[]> = {};
  for (const [name, value] of response.headers) {
    if (name === "set-cookie" || HOP_HEADERS.has(name)) continue;
    out[name] = value;
  }
  const cookies = response.headers.getSetCookie();
  if (cookies.length > 0) out["set-cookie"] = cookies;
  const body = head || response.body === null ? null : Buffer.from(await response.arrayBuffer());
  res.writeHead(response.status, out);
  res.end(body ?? undefined);
}

function bracket(host: string): string {
  return host.includes(":") && !host.startsWith("[") ? `[${host}]` : host;
}

export async function serve(options: ServeOptions): Promise<FakeServer> {
  const bindHost = options.host ?? "127.0.0.1";
  if (!isLoopbackHost(bindHost)) {
    throw new Error(`serve: refusing to bind ${bindHost}; the fake serves loopback only (127.0.0.1, ::1, localhost)`);
  }
  const { fake } = options;
  const caller = options.caller ?? "tester";
  let origin = "";

  const answer = async (req: IncomingMessage): Promise<Response> => {
    const target = req.url ?? "/";
    const path = target.split("?", 1)[0]!;
    const method = (req.method ?? "GET").toUpperCase();
    const body = await readBody(req);
    const headers = requestHeaders(req);
    const init: RequestInit = { method, headers, body, redirect: "manual" };
    // A missing peer address is not loopback: the fake then refuses control.
    const remoteAddress = req.socket.remoteAddress ?? "";

    if (path === "/__fake" || path.startsWith("/__fake/")) {
      // Built from the Host header, so the fake can refuse a rebinding name.
      const hostHeader = req.headers.host ?? new URL(origin).host;
      let url: URL;
      try {
        url = new URL(`http://${hostHeader}${target}`);
      } catch {
        return jsonResponse(400, { error: "invalid_request", message: "bad Host header" });
      }
      return fake.handle(new Request(url, init), { caller, remoteAddress, allowControl: true });
    }

    const slash = path.indexOf("/", 1);
    const upstreamHost = slash === -1 ? path.slice(1) : path.slice(1, slash);
    if (!HOST_SEGMENT.test(upstreamHost)) {
      return jsonResponse(404, {
        error: "fake_no_upstream_host",
        message: `serve upstream calls as ${origin}/<host><path>, e.g. ${origin}/api.example.test/v1/...`,
      });
    }
    const rest = target.slice(1 + upstreamHost.length);
    const url = new URL(`https://${upstreamHost}${rest.startsWith("/") ? rest : `/${rest}`}`);
    return fake.handle(new Request(url, init), { caller, remoteAddress, allowControl: false, linkBase: origin });
  };

  const server = createServer((req, res) => {
    answer(req)
      .catch((err: unknown) =>
        jsonResponse(500, { error: "fake_internal_error", message: err instanceof Error ? err.message : String(err) }),
      )
      .then((response) => writeResponse(res, response, (req.method ?? "").toUpperCase() === "HEAD"))
      .catch(() => res.destroy());
  });

  await new Promise<void>((resolve, reject) => {
    server.once("error", reject);
    server.listen(options.port ?? 0, bindHost, () => {
      server.off("error", reject);
      resolve();
    });
  });
  const port = (server.address() as AddressInfo).port;
  origin = `http://${bracket(bindHost)}:${port}`;

  return {
    host: bindHost,
    port,
    origin,
    close: () =>
      new Promise<void>((resolve, reject) => {
        server.close((err) => (err ? reject(err) : resolve()));
        server.closeAllConnections();
      }),
  };
}
