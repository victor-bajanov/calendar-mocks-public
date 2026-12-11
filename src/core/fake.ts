/**
 * The fake: mounts modules onto one store, clock and journal, and answers
 * every request through `handle(Request) → Response`. Runtime-neutral: a
 * server, an outbound-request router or a client's `fetch` option all call
 * the same function.
 *
 * Data plane: the router picks a module's route by host, method and path;
 * interceptors wrap it; the exchange is journaled. Anything unrouted is a
 * `501 fake_unimplemented`. Control plane: `/__fake/*`, loopback only, never
 * journaled (see control.ts).
 */

import { Clock, type ClockOptions } from "./clock.ts";
import { coreControlRoutes, isLoopbackAddress, isLoopbackHost, RESERVED_SEED_SECTIONS } from "./control.ts";
import { FakeHttpError, FakeUnimplementedError, json, unimplementedResponse, type UnimplementedDetail } from "./errors.ts";
import { Journal } from "./journal.ts";
import { assertModuleName, type ControlContext, type ControlRouteDefinition, type FakeModule, type Interceptor, type ModuleContext, type SeedHandler } from "./module.ts";
import { linkBuilder, Router, type RouteContext } from "./router.ts";
import { NextSignIn } from "./signin.ts";
import { Store, type Account } from "./store.ts";
import { exportSnapshot, importSnapshot, snapshotControlRoutes, type ImportOptions, type Snapshot, type SnapshotDeps } from "../shared/snapshot.ts";

export interface FakeOptions {
  /** Seed for deterministic ids. Default "calendar-mocks". */
  seed?: string;
  /** A clock to share, or options for a new one. Default: real time. */
  clock?: Clock | ClockOptions;
  /** Modules to mount, in order (which is also interceptor order). */
  modules?: readonly FakeModule[];
  /**
   * How the fake makes its own HTTP calls (webhook deliveries, validation
   * handshakes). Supplied by the host, which decides where they may go.
   * Default: none, and every outbound call fails (fail closed).
   */
  outbound?: FetchLike;
}

/** Facts about a request that the request itself doesn't carry. */
export interface HandleContext {
  /** Who is calling, for the journal (e.g. "app", "tester"). Default "unknown". */
  caller?: string;
  /**
   * The peer address, when served over a socket. When given, control needs
   * it to be loopback; when missing, only the explicit grant below counts.
   */
  remoteAddress?: string;
  /**
   * Grants this request the control plane. Default false (fail closed): the
   * system under test's own calls and a plain `fake.fetch` never reach it.
   * The standalone server's loopback control port, and a host process
   * calling in-process, pass true.
   */
  allowControl?: boolean;
  /**
   * The origin this request was served on, when the server exposes upstream
   * hosts under `/<host>/...` of its own origin (e.g.
   * "http://127.0.0.1:8788"). Handlers' `link()` then points links there.
   */
  linkBase?: string;
}

export type FetchLike = (input: string | URL | Request, init?: RequestInit) => Promise<Response>;

const CORE = "core";

const noOutbound: FetchLike = () =>
  Promise.reject(new Error("no outbound transport: pass createFake({ outbound }) to let the fake make calls"));
const DEFAULT_SEED = "calendar-mocks";

function isJsonContentType(value: string | null): boolean {
  return value !== null && value.split(";")[0]!.trim().toLowerCase() === "application/json";
}

function headersObject(headers: Headers): Record<string, string> {
  return Object.fromEntries(headers);
}

function errorResponse(err: unknown): { response: Response; unimplemented: UnimplementedDetail | null; error: string | null } {
  if (err instanceof FakeHttpError) return { response: err.toResponse(), unimplemented: null, error: null };
  if (err instanceof FakeUnimplementedError) {
    return { response: unimplementedResponse(err.detail), unimplemented: err.detail, error: null };
  }
  const message = err instanceof Error ? err.message : String(err);
  return { response: json({ error: "fake_internal_error", message }, { status: 500 }), unimplemented: null, error: message };
}

export class Fake {
  readonly clock: Clock;
  readonly store: Store;
  readonly journal = new Journal();
  readonly signIn: NextSignIn;
  /** `handle` as a `fetch` implementation, caller "unknown". */
  readonly fetch: FetchLike;

  readonly #router = new Router();
  readonly #control = new Map<string, { module: string; def: ControlRouteDefinition }>();
  readonly #seedSections = new Map<string, { module: string; handler: SeedHandler }>();
  readonly #outboxes = new Map<string, { module: string; read: () => unknown[] }>();
  readonly #interceptors: Interceptor[] = [];
  readonly #resetHooks: (() => void)[] = [];
  readonly #accountDeleteHooks: ((account: Account) => void)[] = [];
  readonly #outbound: FetchLike;
  readonly #names = new Map<string, "module" | "shared service" | "core">([[CORE, "core"]]);
  readonly #sharedServices = new Map<string, { factory: unknown; value: unknown; ready: boolean }>();

  constructor(options: FakeOptions = {}) {
    this.clock = options.clock instanceof Clock ? options.clock : new Clock(options.clock);
    this.store = new Store({ seed: options.seed ?? DEFAULT_SEED });
    this.signIn = new NextSignIn(this.store.directory);
    this.fetch = this.fetcher("unknown");
    this.#outbound = options.outbound ?? noOutbound;

    const core = coreControlRoutes({
      clock: this.clock,
      store: this.store,
      journal: this.journal,
      signIn: this.signIn,
      reset: (o) => this.reset(o),
      seedSections: () => new Map([...this.#seedSections].map(([k, v]) => [k, v.handler])),
      accountDeleteHooks: () => [...this.#accountDeleteHooks],
      outboxes: () => new Map([...this.#outboxes].map(([k, v]) => [k, v.read])),
      routes: () => ({
        routes: this.#router.list(),
        control: [...this.#control.values()].map(({ module, def }) => ({ module, method: def.method, path: def.path })),
      }),
    });
    for (const def of core) this.#addControl(CORE, def);
    for (const def of snapshotControlRoutes(this.#snapshotDeps())) this.#addControl(CORE, def);

    for (const module of options.modules ?? []) {
      this.#claimName(module.name, "module");
      module.setup(this.#context(module.name));
    }
  }

  #snapshotDeps(): SnapshotDeps {
    return { clock: this.clock, store: this.store, signIn: this.signIn };
  }

  /** The whole state as a versioned document (see shared/snapshot.ts). */
  exportSnapshot(): Snapshot {
    return exportSnapshot(this.#snapshotDeps());
  }

  /**
   * Replaces the state with a snapshot's, all or nothing; throws
   * `SnapshotError`. Keeps quirks, settings and the journal.
   */
  importSnapshot(snapshot: unknown, options: ImportOptions = {}): void {
    importSnapshot(this.#snapshotDeps(), snapshot, options);
  }

  /** Module names and shared-service keys share one namespace (slots, controls). */
  #claimName(name: string, what: "module" | "shared service"): void {
    assertModuleName(name);
    const taken = this.#names.get(name);
    if (taken === what) throw new Error(`${what} ${name} is already mounted`);
    if (taken) throw new Error(`${what} ${name} clashes with the ${taken} of that name`);
    this.#names.set(name, what);
  }

  #shared<T>(key: string, factory: (ctx: ModuleContext) => T): T {
    const existing = this.#sharedServices.get(key);
    if (existing) {
      if (existing.factory !== factory) throw new Error(`shared service ${key} was requested with two different factories`);
      if (!existing.ready) throw new Error(`shared service ${key} was requested while it was being created`);
      return existing.value as T;
    }
    this.#claimName(key, "shared service");
    const entry: { factory: unknown; value: unknown; ready: boolean } = { factory, value: undefined, ready: false };
    this.#sharedServices.set(key, entry);
    entry.value = factory(this.#context(key));
    entry.ready = true;
    return entry.value as T;
  }

  /** A `fetch` implementation that journals its requests under `caller`. */
  fetcher(caller: string, context: Omit<HandleContext, "caller"> = {}): FetchLike {
    return (input, init) => this.handle(new Request(input, init), { ...context, caller });
  }

  async handle(request: Request, context: HandleContext = {}): Promise<Response> {
    const url = new URL(request.url);
    if (url.pathname === "/__fake" || url.pathname.startsWith("/__fake/")) {
      return this.#handleControl(request, url, context);
    }
    const caller = context.caller ?? "unknown";
    const atMs = this.clock.now();
    const requestBody = request.body === null ? null : await request.clone().text();
    const resolution = this.#router.resolve(request.method, url, request.headers);

    let response: Response;
    let unimplemented: UnimplementedDetail | null = null;
    let error: string | null = null;
    let module: string | null = null;
    let route: string | null = null;
    if (resolution.kind === "unimplemented") {
      unimplemented = resolution.detail;
      response = unimplementedResponse(resolution.detail);
    } else {
      module = resolution.module;
      route = resolution.route.name;
      const rctx: RouteContext = {
        request,
        url,
        params: resolution.params,
        caller,
        module,
        route,
        link: linkBuilder(context.linkBase),
      };
      const handler = resolution.route.handler;
      // A handler's thrown error becomes its response here, innermost, so
      // every interceptor's `next()` resolves to a Response.
      const runHandler = async (): Promise<Response> => {
        try {
          return await handler(rctx);
        } catch (err) {
          let r: Response;
          ({ response: r, unimplemented, error } = errorResponse(err));
          return r;
        }
      };
      const run = (i: number): Promise<Response> => {
        const interceptor = this.#interceptors[i];
        return interceptor ? interceptor(rctx, () => run(i + 1)) : runHandler();
      };
      try {
        response = await run(0);
      } catch (err) {
        ({ response, unimplemented, error } = errorResponse(err));
      }
    }

    this.journal.record({
      direction: "inbound",
      at: new Date(atMs).toISOString(),
      atMs,
      caller,
      method: request.method.toUpperCase(),
      url: url.href,
      host: url.hostname.toLowerCase(),
      path: url.pathname,
      module,
      route,
      status: response.status,
      requestHeaders: headersObject(request.headers),
      requestBody,
      responseHeaders: headersObject(response.headers),
      responseBody: response.body === null ? null : await response.clone().text(),
      unimplemented,
      error,
    });
    return response;
  }

  /** Empties the store, journal and next sign-in, then runs reset hooks. The clock is kept. */
  reset(options: { seed?: string } = {}): void {
    this.store.reset(options);
    this.journal.clear();
    this.signIn.clear();
    for (const hook of this.#resetHooks) hook();
  }

  async #callOut(module: string, request: Request, label: string | null): Promise<Response> {
    const url = new URL(request.url);
    const atMs = this.clock.now();
    const requestBody = request.body === null ? null : await request.clone().text();
    const base = {
      direction: "outbound" as const,
      at: new Date(atMs).toISOString(),
      atMs,
      caller: module,
      method: request.method.toUpperCase(),
      url: url.href,
      host: url.hostname.toLowerCase(),
      path: url.pathname,
      module,
      route: label,
      requestHeaders: headersObject(request.headers),
      requestBody,
      unimplemented: null,
    };
    let response: Response;
    try {
      response = await this.#outbound(request);
    } catch (err) {
      const message = err instanceof Error ? err.message : String(err);
      this.journal.record({ ...base, status: 0, responseHeaders: {}, responseBody: null, error: message });
      throw err;
    }
    this.journal.record({
      ...base,
      status: response.status,
      responseHeaders: headersObject(response.headers),
      responseBody: response.body === null ? null : await response.clone().text(),
      error: null,
    });
    return response;
  }

  async #handleControl(request: Request, url: URL, context: HandleContext): Promise<Response> {
    if (context.allowControl !== true) {
      return json(
        { error: "fake_control_forbidden", message: "this request was handed over without control-plane access" },
        { status: 403 },
      );
    }
    if (!isLoopbackHost(url.hostname) || (context.remoteAddress !== undefined && !isLoopbackAddress(context.remoteAddress))) {
      return json(
        { error: "fake_control_loopback_only", message: "the /__fake control plane is served on loopback only" },
        { status: 403 },
      );
    }
    const method = request.method.toUpperCase();
    // A browser can send a "simple" cross-origin POST (text/plain, a form)
    // to loopback without a preflight; requiring JSON shuts that door.
    if (method !== "GET" && method !== "HEAD" && !isJsonContentType(request.headers.get("content-type"))) {
      return json(
        { error: "unsupported_media_type", message: "mutating control calls need content-type: application/json" },
        { status: 415 },
      );
    }
    const entry = this.#control.get(`${method} ${url.pathname}`);
    if (!entry) {
      return unimplementedResponse({ kind: "control", what: `control ${method} ${url.pathname}`, method, path: url.pathname });
    }
    const ctx: ControlContext = {
      request,
      url,
      json: async () => {
        const text = await request.text();
        if (text.trim() === "") return undefined;
        try {
          return JSON.parse(text) as unknown;
        } catch {
          throw new FakeHttpError(400, { error: "invalid_json", message: "the request body is not JSON" });
        }
      },
    };
    try {
      return await entry.def.handler(ctx);
    } catch (err) {
      return errorResponse(err).response;
    }
  }

  #addControl(module: string, def: ControlRouteDefinition): void {
    if (!def.path.startsWith("/__fake/")) throw new Error(`control path ${def.path} must start with /__fake/`);
    const key = `${def.method.toUpperCase()} ${def.path}`;
    const taken = this.#control.get(key);
    if (taken) throw new Error(`control ${key} (${module}) is already registered by ${taken.module}`);
    this.#control.set(key, { module, def: { ...def, method: def.method.toUpperCase() } });
  }

  #context(module: string): ModuleContext {
    const fake = this;
    return {
      module,
      clock: this.clock,
      store: this.store,
      get ids() {
        return fake.store.ids;
      },
      directory: this.store.directory,
      journal: this.journal,
      signIn: this.signIn,
      outbound: (request, options) => this.#callOut(module, request, options?.label ?? null),
      route: (def) => this.#router.add(module, def),
      control: (def) => this.#addControl(module, def),
      state: (name, def) => this.store.defineSlot(`${module}.${name}`, def),
      seedSection: (name, handler) => {
        if (RESERVED_SEED_SECTIONS.has(name)) throw new Error(`seed section ${name} is reserved by the core`);
        const taken = this.#seedSections.get(name);
        if (taken) throw new Error(`seed section ${name} (${module}) is already registered by ${taken.module}`);
        this.#seedSections.set(name, { module, handler });
      },
      outbox: (name, read) => {
        const taken = this.#outboxes.get(name);
        if (taken) throw new Error(`outbox ${name} (${module}) is already registered by ${taken.module}`);
        this.#outboxes.set(name, { module, read });
      },
      intercept: (interceptor) => {
        this.#interceptors.push(interceptor);
      },
      onLoad: (hook) => this.store.onLoad(hook),
      onReset: (hook) => {
        this.#resetHooks.push(hook);
      },
      onAccountDelete: (hook) => {
        this.#accountDeleteHooks.push(hook);
      },
      significantHeader: (name) => this.#router.addSignificantHeader(name),
      subjectGenerator: (provider, generator) => this.store.directory.setSubjectGenerator(provider, generator),
      shared: (key, factory) => this.#shared(key, factory),
    };
  }
}

export function createFake(options: FakeOptions = {}): Fake {
  return new Fake(options);
}
