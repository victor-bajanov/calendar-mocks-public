/**
 * The core control plane under `/__fake/*`: reset, seed, clock, next sign-in,
 * journal, state, outbox and a route listing. Modules add their own calls
 * (quirks, snapshots, webhook flushing...) through `ModuleContext.control`.
 *
 * Access is loopback only: the request URL's host must be a loopback name or
 * address, the peer (when the server reports one) must be loopback, and a
 * request handed over with `allowControl: false` (the system under test's
 * own outbound calls, routed in-process) is refused whatever its URL.
 */

import { FakeHttpError, FakeUnimplementedError, json } from "./errors.ts";
import type { Clock } from "./clock.ts";
import type { Journal, JournalQuery } from "./journal.ts";
import type { ControlRouteDefinition, SeedHandler } from "./module.ts";
import type { RouteInfo } from "./router.ts";
import type { NextSignIn } from "./signin.ts";
import type { Account, AccountInput, Json, Store, Tenant, TenantInput } from "./store.ts";

export function isLoopbackHost(hostname: string): boolean {
  const h = hostname.toLowerCase().replace(/^\[|\]$/g, "");
  return h === "localhost" || isLoopbackAddress(h);
}

export function isLoopbackAddress(address: string): boolean {
  const a = address.toLowerCase().replace(/^\[|\]$/g, "").replace(/%.*$/, "");
  return a === "::1" || /^127\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(a) || /^::ffff:127\.\d{1,3}\.\d{1,3}\.\d{1,3}$/.test(a);
}

/** What the core control calls need from the fake. */
export interface ControlDeps {
  clock: Clock;
  store: Store;
  journal: Journal;
  signIn: NextSignIn;
  reset(options: { seed?: string }): void;
  seedSections(): ReadonlyMap<string, SeedHandler>;
  /** Every module's `onAccountDelete` hook, in mount order. */
  accountDeleteHooks(): readonly ((account: Account) => void)[];
  outboxes(): ReadonlyMap<string, () => unknown[]>;
  routes(): { routes: RouteInfo[]; control: { module: string; method: string; path: string }[] };
}

/** Seed keys the core applies itself; modules can't claim them. */
export const RESERVED_SEED_SECTIONS = new Set(["tenants", "accounts"]);

function bad(error: string, message: string): FakeHttpError {
  return new FakeHttpError(400, { error, message });
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

/** Checks one seed object's fields: required strings, optional typed rest, nothing unknown. */
function fields(
  what: string,
  value: unknown,
  spec: Record<string, "string" | "string?" | "string|null?" | "strings?" | "object?">,
): Record<string, unknown> {
  if (!isObject(value)) throw new Error(`${what} must be an object`);
  for (const key of Object.keys(value)) {
    if (!(key in spec)) throw new Error(`${what}: unknown field ${JSON.stringify(key)}`);
  }
  for (const [key, type] of Object.entries(spec)) {
    const v = value[key];
    const optional = type.endsWith("?");
    if (v === undefined) {
      if (optional) continue;
      throw new Error(`${what}: ${key} is required`);
    }
    const ok =
      type.startsWith("string|null")
        ? v === null || typeof v === "string"
        : type.startsWith("strings")
          ? Array.isArray(v) && v.every((s) => typeof s === "string")
          : type.startsWith("object")
            ? isObject(v)
            : typeof v === "string";
    if (!ok) throw new Error(`${what}: ${key} has the wrong type`);
  }
  return value;
}

function list(what: string, value: unknown): unknown[] {
  if (value === undefined) return [];
  if (!Array.isArray(value)) throw new Error(`${what} must be a list`);
  return value;
}

async function applySeed(deps: ControlDeps, body: unknown): Promise<Response> {
  if (!isObject(body)) throw bad("invalid_seed", "the seed must be a JSON object");
  const sections = deps.seedSections();
  for (const key of Object.keys(body)) {
    if (!RESERVED_SEED_SECTIONS.has(key) && !sections.has(key)) {
      return json(
        { error: "fake_unimplemented", kind: "seed_section", what: `seed section ${JSON.stringify(key)}` },
        { status: 501 },
      );
    }
  }
  const before = deps.store.dump();
  const afterCommit: (() => void | Promise<void>)[] = [];
  let response: Response;
  try {
    const tenants: Tenant[] = list("tenants", body.tenants).map((t, i) => {
      const f = fields(`tenants[${i}]`, t, {
        id: "string?",
        provider: "string",
        kind: "string",
        domain: "string|null?",
        displayName: "string|null?",
        attributes: "object?",
      });
      return deps.store.directory.addTenant(f as unknown as TenantInput);
    });
    const accounts: Account[] = list("accounts", body.accounts).map((a, i) => {
      const f = fields(`accounts[${i}]`, a, {
        provider: "string",
        address: "string",
        subject: "string?",
        displayName: "string?",
        tenant: "string|null?",
        aliases: "strings?",
        attributes: "object?",
      });
      return deps.store.directory.addAccount(f as unknown as AccountInput & { attributes?: Record<string, Json> });
    });
    const results: Record<string, unknown> = {};
    for (const [name, handler] of sections) {
      if (Object.hasOwn(body, name)) {
        results[name] = (await handler(body[name], { afterCommit: (step) => void afterCommit.push(step) })) ?? null;
      }
    }
    response = json({ tenants, accounts, sections: results });
  } catch (err) {
    deps.store.rollback(before);
    if (err instanceof FakeHttpError || err instanceof FakeUnimplementedError) throw err;
    throw bad("invalid_seed", err instanceof Error ? err.message : String(err));
  }
  // Committed: a failing step is a 500 with the seed kept, not a rollback.
  for (const step of afterCommit) await step();
  return response;
}

const JOURNAL_STRING_FILTERS = ["caller", "method", "host", "path", "pathPrefix", "module", "route"] as const;
const JOURNAL_INT_FILTERS = ["status", "since", "limit"] as const;

function journalQuery(params: URLSearchParams): JournalQuery {
  const q: JournalQuery = {};
  for (const [key, value] of params) {
    if ((JOURNAL_STRING_FILTERS as readonly string[]).includes(key)) {
      q[key as (typeof JOURNAL_STRING_FILTERS)[number]] = value;
    } else if ((JOURNAL_INT_FILTERS as readonly string[]).includes(key)) {
      if (!/^\d+$/.test(value)) throw bad("invalid_query", `${key} must be a non-negative integer`);
      q[key as (typeof JOURNAL_INT_FILTERS)[number]] = Number(value);
    } else if (key === "direction") {
      if (value !== "inbound" && value !== "outbound") throw bad("invalid_query", "direction must be inbound or outbound");
      q.direction = value;
    } else if (key === "unimplemented" || key === "fault") {
      if (value !== "true" && value !== "false") throw bad("invalid_query", `${key} must be true or false`);
      q[key] = value === "true";
    } else {
      throw bad("invalid_query", `unknown journal filter ${JSON.stringify(key)}`);
    }
  }
  return q;
}

function clockChange(deps: ControlDeps, body: unknown): Response {
  if (!isObject(body)) throw bad("invalid_clock", "body must be an object with instant or advanceMs");
  const keys = Object.keys(body);
  if (keys.length !== 1 || !["instant", "advanceMs"].includes(keys[0]!)) {
    throw bad("invalid_clock", "give exactly one of instant, advanceMs");
  }
  try {
    if ("instant" in body) {
      const instant = body.instant;
      if (typeof instant !== "string" && typeof instant !== "number") throw new Error("instant must be ISO-8601 or epoch ms");
      deps.clock.setInstant(instant);
    } else {
      if (typeof body.advanceMs !== "number") throw new Error("advanceMs must be a number");
      deps.clock.advance(body.advanceMs);
    }
  } catch (err) {
    if (err instanceof FakeHttpError) throw err;
    throw bad("invalid_clock", err instanceof Error ? err.message : String(err));
  }
  return json(deps.clock.toJSON());
}

function setNextSignIn(deps: ControlDeps, body: unknown): Response {
  if (!isObject(body) || (body.address !== null && typeof body.address !== "string")) {
    throw bad("invalid_sign_in", "body must be {address: string | null, provider?: string}");
  }
  if (body.provider !== undefined && typeof body.provider !== "string") {
    throw bad("invalid_sign_in", "provider must be a string");
  }
  if (body.address === null) {
    deps.signIn.set(null);
    return json({ nextSignIn: null });
  }
  const candidates = deps.store.directory
    .findAccounts(body.address)
    .filter((a) => body.provider === undefined || a.provider === body.provider);
  if (candidates.length === 0) throw bad("unknown_account", `no account answers to ${body.address}`);
  if (candidates.length > 1) {
    throw bad("ambiguous_account", `${body.address} has accounts on ${candidates.map((a) => a.provider).join(", ")}; name a provider`);
  }
  deps.signIn.set(candidates[0]!.key);
  return json({ nextSignIn: candidates[0] });
}

/**
 * Drops from `value` every map entry keyed by one of `names`, and every
 * record (in a map or a list) one of whose own string fields is one of them.
 */
function purgeNames(value: unknown, names: ReadonlySet<string>): unknown {
  const namesIt = (v: unknown) => isObject(v) && Object.values(v).some((x) => typeof x === "string" && names.has(x));
  if (Array.isArray(value)) return value.filter((v) => !namesIt(v)).map((v) => purgeNames(v, names));
  if (!isObject(value)) return value;
  const out: Record<string, unknown> = {};
  for (const [k, v] of Object.entries(value)) {
    if (!names.has(k) && !namesIt(v)) out[k] = purgeNames(v, names);
  }
  return out;
}

/**
 * Deletes one provider account: its directory entry, and every slot entry
 * keyed by its subject, `accountRef` (`<provider>:<subject>`) or directory
 * key, or naming one of them in a field of its own, after each module's
 * `onAccountDelete` hook has removed what that misses. Everything else stays
 * (another provider's account at the same address, the same address in
 * other people's events). All or nothing, then the `onLoad` hooks run.
 */
function deleteAccount(deps: ControlDeps, body: unknown): Response {
  const invalid = () => bad("invalid_account_delete", "body must be {address: string, provider?: string}");
  if (!isObject(body) || typeof body.address !== "string" || Object.keys(body).some((k) => k !== "address" && k !== "provider")) throw invalid();
  if (body.provider !== undefined && typeof body.provider !== "string") throw invalid();
  const candidates = deps.store.directory
    .findAccounts(body.address)
    .filter((a) => body.provider === undefined || a.provider === body.provider);
  if (candidates.length === 0) throw bad("unknown_account", `no account answers to ${body.address}`);
  if (candidates.length > 1) {
    throw bad("ambiguous_account", `${body.address} has accounts on ${candidates.map((a) => a.provider).join(", ")}; name a provider`);
  }
  const account = candidates[0]!;
  const names = new Set([account.subject, `${account.provider}:${account.subject}`, account.key]);
  const before = deps.store.dump();
  // Any failure from the first hook to the last `onLoad` puts the store back.
  // What a hook already sent out of the store can't be undone: a change it
  // announced (the Google attendees' cancellations) may have queued a push
  // to a channel, which stays queued.
  try {
    for (const hook of deps.accountDeleteHooks()) hook(account);
    const dump = deps.store.dump();
    dump.directory.accounts = dump.directory.accounts.filter((a) => a.key !== account.key);
    dump.slots = purgeNames(dump.slots, names) as typeof dump.slots;
    deps.store.prepareLoad(dump)();
  } catch (err) {
    deps.store.rollback(before);
    throw err;
  }
  return json({ deleted: account });
}

export function coreControlRoutes(deps: ControlDeps): ControlRouteDefinition[] {
  return [
    {
      method: "POST",
      path: "/__fake/reset",
      handler: async ({ json: body }) => {
        const b = (await body()) ?? {};
        if (!isObject(b) || (b.seed !== undefined && typeof b.seed !== "string")) {
          throw bad("invalid_reset", "body must be {} or {seed: string}");
        }
        deps.reset(typeof b.seed === "string" ? { seed: b.seed } : {});
        return json({ ok: true, seed: deps.store.ids.seed });
      },
    },
    { method: "POST", path: "/__fake/seed", handler: async ({ json: body }) => applySeed(deps, await body()) },
    { method: "GET", path: "/__fake/clock", handler: () => json(deps.clock.toJSON()) },
    { method: "POST", path: "/__fake/clock", handler: async ({ json: body }) => clockChange(deps, await body()) },
    { method: "GET", path: "/__fake/next-sign-in", handler: () => json({ nextSignIn: deps.signIn.peek() ?? null }) },
    { method: "PUT", path: "/__fake/next-sign-in", handler: async ({ json: body }) => setNextSignIn(deps, await body()) },
    { method: "POST", path: "/__fake/accounts/delete", handler: async ({ json: body }) => deleteAccount(deps, await body()) },
    {
      method: "GET",
      path: "/__fake/journal",
      handler: ({ url }) => {
        const q = journalQuery(url.searchParams);
        return json({ entries: deps.journal.query(q), lastSeq: deps.journal.lastSeq });
      },
    },
    {
      method: "GET",
      path: "/__fake/state",
      handler: () => json({ clock: deps.clock.toJSON(), store: deps.store.dump() }),
    },
    {
      method: "GET",
      path: "/__fake/outbox",
      handler: ({ url }) => {
        const wanted = url.searchParams.getAll("source");
        const all = deps.outboxes();
        for (const name of wanted) {
          if (!all.has(name)) throw new FakeHttpError(400, { error: "unknown_outbox", message: `no outbox ${name}` });
        }
        const outboxes: Record<string, unknown[]> = {};
        for (const [name, read] of all) {
          if (wanted.length === 0 || wanted.includes(name)) outboxes[name] = read();
        }
        return json({ outboxes });
      },
    },
    { method: "GET", path: "/__fake/routes", handler: () => json(deps.routes()) },
  ];
}
