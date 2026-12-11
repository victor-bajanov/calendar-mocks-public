/**
 * Quirk framework: named, opt-in deviations from well-behaved provider
 * behaviour, each reproducing a known live incident or documented provider
 * behaviour (throttling, a stale sync token, a stuck free/busy, a dropped
 * webhook). The default is none: the fake is well-behaved and instant.
 *
 * Modules define quirks; a run enables them (`PUT /__fake/quirks`), one by
 * one or as a named profile, each activation optionally scoped to modules,
 * accounts, routes and callers and limited to a number of uses. A quirk acts
 * in one of two ways:
 * - `intercept`: wraps every matching data-plane request of the module that
 *   defined it, so it can answer instead of the handler (a 429) or alter
 *   the handler's response.
 * - a switch the defining module asks about with `check(name, context)`
 *   (a change log refusing a token, the dispatcher dropping a delivery).
 *
 * A name is a behaviour, not an implementation: several modules may each
 * define `throttle` their own way (one implementation per name and module).
 * Enabling a name enables it in every module that defines it, each running
 * its own implementation on its own routes only; `scope.modules` narrows it.
 *
 * Active quirks are run configuration, like the clock: `reset` and snapshot
 * import keep them. `PUT /__fake/quirks` with `{}` clears them.
 *
 * Shared per fake (`ctx.shared("quirks")`): `quirks(ctx)` returns a view of
 * the one registry bound to the calling module.
 */

import { FakeHttpError, json } from "../core/errors.ts";
import type { ModuleContext } from "../core/module.ts";
import type { RouteContext } from "../core/router.ts";
import { accountRef, type Account, type Json } from "../core/store.ts";

export interface QuirkInterceptContext<P extends Json = Json> {
  route: RouteContext;
  params: P;
  /** The request's account, when the module resolves one (`resolveAccounts`). */
  account: Account | undefined;
  /** Runs the rest of the chain (further quirks, then the handler). */
  next: () => Promise<Response>;
}

export interface QuirkDefinition<P extends Json = Json> {
  /** `snake_case`. */
  name: string;
  description: string;
  /** The live incident, runbook entry or provider doc this reproduces. */
  cites: string;
  /**
   * Validates and normalises an activation's params; throw to refuse.
   * Without it, the quirk takes no params (absent, null or `{}`).
   */
  params?: (raw: unknown) => P;
  /** Wraps the defining module's matching requests. Without it, the quirk is a `check` switch. */
  intercept?: (ctx: QuirkInterceptContext<P>) => Promise<Response>;
}

/**
 * Where an activation applies; every list given must match, and an absent
 * list matches everything.
 * - `modules`: the defining modules it applies to.
 * - `accounts`: an address or alias (case-insensitive), or an `accountRef`.
 * - `routes`: `<module>/<route>` globs (`*` matches any run of characters).
 * - `callers`: the handle context's caller (e.g. "app", "tester").
 */
export interface QuirkScope {
  modules?: string[];
  accounts?: string[];
  routes?: string[];
  callers?: string[];
}

export interface QuirkActivation {
  name: string;
  params?: unknown;
  scope?: QuirkScope;
  /** Uses before the activation goes inert (shared by every module). Default: unlimited. */
  times?: number;
}

export interface ActiveQuirk {
  id: number;
  name: string;
  /** The params as given (each module normalises its own copy). */
  params: Json;
  /** The modules it applies to. */
  modules: string[];
  scope: QuirkScope;
  times: number | null;
  /** Uses left, or null when unlimited. */
  remaining: number | null;
  /** How often it has applied. */
  fired: number;
  /** "explicit", or "profile:<name>". */
  source: string;
}

/** What a `check` caller knows about the situation. */
export interface QuirkMatchContext {
  account?: Account | null;
  /** `<module>/<route>`. */
  route?: string | null;
  caller?: string | null;
}

export interface QuirkConfig {
  profile?: string;
  quirks?: QuirkActivation[];
}

/** A refused quirk configuration (the control plane's 400). */
export class QuirkConfigError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "QuirkConfigError";
  }
}

export type AccountResolver = (route: RouteContext) => Account | undefined;

export interface QuirkInfo {
  name: string;
  module: string;
  description: string;
  cites: string;
  intercepts: boolean;
}

/** The registry, as seen by one module. */
export interface Quirks {
  /** Defines this module's implementation of `name`. */
  define<P extends Json>(definition: QuirkDefinition<P>): void;
  defineProfile(name: string, activations: QuirkActivation[], description?: string): void;
  /** How to tell a request's account on this module's routes (account scopes). */
  resolveAccounts(resolver: AccountResolver): void;
  /** Replaces the active set: the profile's activations, then `quirks`. All or nothing. */
  set(config: QuirkConfig): ActiveQuirk[];
  clear(): void;
  active(): ActiveQuirk[];
  /**
   * This module's params for the first live activation of `name` matching
   * `context`, spending one use; else undefined. Throws when this module
   * doesn't define `name`.
   */
  check<P extends Json = Json>(name: string, context?: QuirkMatchContext): P | undefined;
  definitions(): QuirkInfo[];
}

const QUIRK_NAME = /^[a-z][a-z0-9_]*$/;
const PROFILE_NAME = /^[a-z][a-z0-9_-]*$/;
const SCOPE_KEYS = ["modules", "accounts", "routes", "callers"] as const;

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function glob(pattern: string): RegExp {
  return new RegExp(`^${pattern.split("*").map((p) => p.replace(/[.+?^${}()|[\]\\]/g, "\\$&")).join(".*")}$`);
}

interface Live extends ActiveQuirk {
  routeRes: RegExp[] | null;
  /** Normalised params per applicable module. */
  paramsBy: Map<string, Json>;
}

interface MatchFacts {
  account: Account | null | undefined;
  route: string | null | undefined;
  caller: string | null | undefined;
}

interface QuirkCore {
  view(module: string): Quirks;
}

function createQuirkCore(ctx: ModuleContext): QuirkCore {
  /** name -> module -> definition, in definition order. */
  const defs = new Map<string, Map<string, QuirkDefinition<Json>>>();
  const profiles = new Map<string, { description: string; activations: QuirkActivation[] }>([
    ["default", { description: "none: well-behaved and instant", activations: [] }],
  ]);
  const resolvers = new Map<string, AccountResolver>();
  let profile = "default";
  let live: Live[] = [];
  let nextId = 1;

  const accountMatches = (scope: string[], account: Account | null | undefined): boolean => {
    if (!account) return false;
    return scope.some((s) => {
      const v = s.trim().toLowerCase();
      return v === account.address || account.aliases.includes(v) || s === accountRef(account);
    });
  };

  const matches = (q: Live, module: string, c: MatchFacts): boolean => {
    if (q.remaining === 0 || !q.paramsBy.has(module)) return false;
    if (q.routeRes && (!c.route || !q.routeRes.some((re) => re.test(c.route!)))) return false;
    if (q.scope.callers && (!c.caller || !q.scope.callers.includes(c.caller))) return false;
    if (q.scope.accounts && !accountMatches(q.scope.accounts, c.account)) return false;
    return true;
  };

  const spend = (q: Live): void => {
    q.fired++;
    if (q.remaining !== null) q.remaining--;
  };

  const view = (q: Live): ActiveQuirk => {
    const { routeRes: _r, paramsBy: _p, ...rest } = q;
    return structuredClone(rest);
  };

  const validate = (a: unknown, source: string, at: string): Live => {
    if (!isObj(a)) throw new QuirkConfigError(`${at}: an activation is an object {name, params?, scope?, times?}`);
    for (const k of Object.keys(a)) {
      if (!["name", "params", "scope", "times"].includes(k)) throw new QuirkConfigError(`${at}: unknown field ${JSON.stringify(k)}`);
    }
    const name = a.name;
    if (typeof name !== "string") throw new QuirkConfigError(`${at}: name must be a string`);
    const byModule = defs.get(name);
    if (!byModule) throw new QuirkConfigError(`${at}: unknown quirk ${JSON.stringify(name)}`);
    const scope: QuirkScope = {};
    if (a.scope !== undefined) {
      if (!isObj(a.scope)) throw new QuirkConfigError(`${at}: scope must be an object`);
      for (const [k, v] of Object.entries(a.scope)) {
        if (!(SCOPE_KEYS as readonly string[]).includes(k)) throw new QuirkConfigError(`${at}: unknown scope key ${JSON.stringify(k)}`);
        if (!Array.isArray(v) || v.length === 0 || !v.every((s) => typeof s === "string" && s !== "")) {
          throw new QuirkConfigError(`${at}: scope.${k} must be a non-empty list of strings`);
        }
        scope[k as (typeof SCOPE_KEYS)[number]] = [...v] as string[];
      }
    }
    const applicable = [...byModule].filter(([module]) => !scope.modules || scope.modules.includes(module));
    if (applicable.length === 0) throw new QuirkConfigError(`${at}: no module in scope.modules defines ${name}`);
    const paramsBy = new Map<string, Json>();
    for (const [module, def] of applicable) {
      try {
        if (def.params) {
          paramsBy.set(module, def.params(structuredClone(a.params)));
        } else {
          if (a.params !== undefined && a.params !== null && !(isObj(a.params) && Object.keys(a.params).length === 0)) {
            throw new Error("it takes no params");
          }
          paramsBy.set(module, {});
        }
      } catch (err) {
        throw new QuirkConfigError(`${at}: bad params for ${name} in module ${module}: ${err instanceof Error ? err.message : String(err)}`);
      }
    }
    let times: number | null = null;
    if (a.times !== undefined) {
      if (typeof a.times !== "number" || !Number.isInteger(a.times) || a.times < 1) {
        throw new QuirkConfigError(`${at}: times must be a positive integer`);
      }
      times = a.times;
    }
    return {
      id: 0,
      name,
      params: a.params === undefined ? {} : (structuredClone(a.params) as Json),
      modules: [...paramsBy.keys()],
      scope,
      times,
      remaining: times,
      fired: 0,
      source,
      routeRes: scope.routes ? scope.routes.map(glob) : null,
      paramsBy,
    };
  };

  const set = (config: QuirkConfig): ActiveQuirk[] => {
    if (!isObj(config)) throw new QuirkConfigError("the quirk config is an object {profile?, quirks?}");
    for (const k of Object.keys(config)) {
      if (k !== "profile" && k !== "quirks") throw new QuirkConfigError(`unknown field ${JSON.stringify(k)}`);
    }
    const profileName = config.profile ?? "default";
    if (typeof profileName !== "string") throw new QuirkConfigError("profile must be a string");
    const p = profiles.get(profileName);
    if (!p) throw new QuirkConfigError(`unknown profile ${JSON.stringify(profileName)}`);
    const explicit = config.quirks ?? [];
    if (!Array.isArray(explicit)) throw new QuirkConfigError("quirks must be a list");
    const next = [
      ...p.activations.map((a, i) => validate(a, `profile:${profileName}`, `profile ${profileName}[${i}]`)),
      ...explicit.map((a, i) => validate(a, "explicit", `quirks[${i}]`)),
    ];
    for (const q of next) q.id = nextId++;
    live = next;
    profile = profileName;
    return live.map(view);
  };

  const definitions = (): QuirkInfo[] =>
    [...defs.values()].flatMap((byModule) =>
      [...byModule].map(([module, d]) => ({ name: d.name, module, description: d.description, cites: d.cites, intercepts: d.intercept !== undefined })),
    );

  const core: QuirkCore = {
    view(module) {
      return {
        define(def) {
          if (!QUIRK_NAME.test(def.name)) throw new Error(`invalid quirk name ${JSON.stringify(def.name)}: snake_case only`);
          if (!def.description || !def.cites) throw new Error(`quirk ${def.name} needs a description and what it cites`);
          let byModule = defs.get(def.name);
          if (!byModule) defs.set(def.name, (byModule = new Map()));
          if (byModule.has(module)) throw new Error(`quirk ${def.name} is already defined by module ${module}`);
          byModule.set(module, def as unknown as QuirkDefinition<Json>);
        },
        defineProfile(name, activations, description = "") {
          if (!PROFILE_NAME.test(name)) throw new Error(`invalid profile name ${JSON.stringify(name)}`);
          if (profiles.has(name)) throw new Error(`quirk profile ${name} is already defined`);
          profiles.set(name, { description, activations: structuredClone(activations) });
        },
        resolveAccounts(resolver) {
          if (resolvers.has(module)) throw new Error(`module ${module} already has a quirk account resolver`);
          resolvers.set(module, resolver);
        },
        set,
        clear() {
          live = [];
          profile = "default";
        },
        active() {
          return live.map(view);
        },
        check<P extends Json = Json>(name: string, context: QuirkMatchContext = {}): P | undefined {
          if (!defs.get(name)?.has(module)) throw new Error(`module ${module} checks quirk ${name}, which it doesn't define`);
          const facts = { account: context.account, route: context.route, caller: context.caller };
          const q = live.find((x) => x.name === name && matches(x, module, facts));
          if (!q) return undefined;
          spend(q);
          return structuredClone(q.paramsBy.get(module)) as P;
        },
        definitions,
      };
    },
  };

  ctx.intercept(async (rctx, next) => {
    const module = rctx.module;
    const own = (q: Live) => defs.get(q.name)?.get(module)?.intercept !== undefined && q.paramsBy.has(module) && q.remaining !== 0;
    const candidates = live.filter(own);
    if (candidates.length === 0) return next();
    let account: Account | undefined;
    if (candidates.some((q) => q.scope.accounts)) account = resolvers.get(module)?.(rctx);
    const facts = { account, route: `${module}/${rctx.route}`, caller: rctx.caller };
    const chain = candidates.filter((q) => matches(q, module, facts));
    const run = (i: number): Promise<Response> => {
      const q = chain[i];
      if (!q) return next();
      spend(q);
      const def = defs.get(q.name)!.get(module)!;
      return def.intercept!({ route: rctx, params: structuredClone(q.paramsBy.get(module)!), account, next: () => run(i + 1) });
    };
    return run(0);
  });

  const state = () => ({
    profile,
    active: live.map(view),
    available: definitions(),
    profiles: [...profiles].map(([name, p]) => ({ name, description: p.description, quirks: structuredClone(p.activations) })),
  });

  ctx.control({ method: "GET", path: "/__fake/quirks", handler: () => json(state()) });
  ctx.control({
    method: "PUT",
    path: "/__fake/quirks",
    handler: async ({ json: body }) => {
      try {
        set(((await body()) ?? {}) as QuirkConfig);
      } catch (err) {
        if (err instanceof QuirkConfigError) throw new FakeHttpError(400, { error: "invalid_quirks", message: err.message });
        throw err;
      }
      return json(state());
    },
  });

  return core;
}

/** The fake's quirk registry (one per fake), as seen by the calling module. */
export function quirks(ctx: ModuleContext): Quirks {
  return ctx.shared("quirks", createQuirkCore).view(ctx.module);
}
