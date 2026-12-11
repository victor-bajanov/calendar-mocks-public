/**
 * How provider modules plug into the fake. A module is a name and a `setup`
 * function; `setup` receives a `ModuleContext` and registers everything the
 * module contributes through it: data-plane routes, state slots, seed
 * sections, control-plane calls, outboxes, interceptors, reset hooks.
 *
 * Modules never import each other or edit a shared registry file, so Google
 * and Microsoft modules can live in separate directories and be mounted in
 * any combination (`createFake({ modules: [...] })`). Clashes (a route, slot,
 * control path, seed section or outbox claimed twice) fail at construction.
 */

import type { Clock } from "./clock.ts";
import type { FetchLike } from "./fake.ts";
import type { IdGenerator } from "./ids.ts";
import type { Journal } from "./journal.ts";
import type { RouteContext, RouteDefinition } from "./router.ts";
import type { NextSignIn } from "./signin.ts";
import type { Account, Directory, SlotDefinition, StateHandle, Store, SubjectGenerator } from "./store.ts";

/** What a control-plane handler gets. */
export interface ControlContext {
  request: Request;
  url: URL;
  /** The parsed JSON body; a malformed body becomes a 400 `invalid_json`. */
  json: () => Promise<unknown>;
}

export type ControlHandler = (ctx: ControlContext) => Response | Promise<Response>;

export interface ControlRouteDefinition {
  method: string;
  /** Exact path under `/__fake/`, e.g. "/__fake/quirks". */
  path: string;
  handler: ControlHandler;
}

/**
 * Wraps the handling of every matched data-plane request (any module's).
 * Call `next()` to continue, or return a response to short-circuit. This is
 * the hook for request-level behaviour such as injected faults.
 */
export type Interceptor = (ctx: RouteContext, next: () => Promise<Response>) => Promise<Response>;

export interface SeedTools {
  /**
   * Queues a step to run only once the whole seed has succeeded (every
   * section applied). Anything that isn't a state-slot mutation goes here.
   */
  afterCommit(step: () => void | Promise<void>): void;
}

/**
 * Applies one top-level section of a `POST /__fake/seed` body. A seed is all
 * or nothing, and the rollback restores the store only, so a handler may
 * mutate its state slots and nothing else: other side effects (timers,
 * deliveries, caches outside slots) go in `afterCommit`, and derived state
 * outside slots is rebuilt in an `onLoad` hook. Throw to reject the seed.
 */
export type SeedHandler = (value: unknown, tools: SeedTools) => unknown | Promise<unknown>;

export interface ModuleContext {
  /** The module's name, as mounted. */
  readonly module: string;
  /** The single time source. Read "now" here, never from `Date`. */
  readonly clock: Clock;
  readonly store: Store;
  /** Deterministic ids, shared by every module (use your own namespaces). */
  readonly ids: IdGenerator;
  readonly directory: Directory;
  readonly journal: Journal;
  /** The control plane's "next sign-in" setting, for authorize handlers. */
  readonly signIn: NextSignIn;

  /**
   * Makes an HTTP call out of the fake (a webhook delivery, a validation
   * handshake) through the transport the host supplied, journaled as
   * "outbound" under this module with `label` as its route. Rejects when
   * the host supplied none, or when the transport fails.
   */
  outbound(request: Request, options?: { label?: string }): Promise<Response>;
  /** Registers a data-plane route. */
  route(def: RouteDefinition): void;
  /** Registers a control-plane call (loopback only, never journaled). */
  control(def: ControlRouteDefinition): void;
  /** Defines a state slot, keyed `<module>.<name>` in dumps. */
  state<T>(name: string, def: SlotDefinition<T>): StateHandle<T>;
  /** Claims a top-level key of the seed body. Throw to reject the seed. */
  seedSection(name: string, handler: SeedHandler): void;
  /** Contributes a named outbox to `GET /__fake/outbox`. */
  outbox(name: string, read: () => unknown[]): void;
  /** Wraps every matched data-plane request. Outermost first, by mount order. */
  intercept(interceptor: Interceptor): void;
  /** Runs after `reset` has emptied the store (timers, caches outside slots). */
  onReset(hook: () => void): void;
  /**
   * Runs when `POST /__fake/accounts/delete` deletes `account`, before the
   * generic purge (which drops slot entries keyed by, or records naming, its
   * subject, ref or key). Remove what that can't see: a compound key, a
   * value nested in a list. Throw to refuse the delete (it rolls back).
   */
  onAccountDelete(hook: (account: Account) => void): void;
  /**
   * Runs after every store load (a seed's rollback, a snapshot import), with
   * the loaded state in place: rebuild anything derived outside slots.
   */
  onLoad(hook: () => void): void;
  /**
   * Marks a request header as significant: a route that doesn't list it in
   * `headers` answers 501 when it's present. Applies to every module's routes.
   */
  significantHeader(name: string): void;
  /** Sets how this module's provider mints account subjects. */
  subjectGenerator(provider: string, generator: SubjectGenerator): void;
  /**
   * One instance per fake of a shared service (the webhook dispatcher, the
   * mailboxes, the quirk registry), so modules that never import each other
   * still meet in it. The first call runs `factory` with a context of its
   * own, named `key` as if it were a mounted module (slots `<key>.*`,
   * control calls, hooks); later calls return that instance. A key is a
   * module name: it can't also be mounted, and one key takes one factory.
   */
  shared<T>(key: string, factory: (ctx: ModuleContext) => T): T;
}

export interface FakeModule {
  readonly name: string;
  setup(ctx: ModuleContext): void;
}

const MODULE_NAME = /^[A-Za-z0-9][A-Za-z0-9_.-]*$/;

/** Throws unless `name` is a valid module (or shared-service) name. */
export function assertModuleName(name: string): void {
  if (!MODULE_NAME.test(name)) {
    throw new Error(`invalid module name ${JSON.stringify(name)}: letters, digits, '.', '_' and '-' only`);
  }
}

/** Declares a module. Validates the name; otherwise the identity. */
export function defineModule(module: FakeModule): FakeModule {
  assertModuleName(module.name);
  return module;
}
