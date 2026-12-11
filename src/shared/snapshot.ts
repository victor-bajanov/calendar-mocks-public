/**
 * Snapshot export and import: the fake's whole state as one versioned JSON
 * document, so a host can save an environment and restore it exactly (a
 * fixture, an instant reset between test runs).
 *
 * A snapshot holds the store (ids, directory, every module's and shared
 * service's state slots, which include subscriptions and pending webhook
 * deliveries) and the clock (the virtual instant and the offset). It does
 * not hold run configuration (active quirks, dispatcher settings) or the
 * journal: an import keeps those, and clears a pending next sign-in.
 *
 * Import is all or nothing. It refuses any other format or version, a
 * malformed document, a slot no mounted module defines and a slot whose
 * `restore` throws, before changing anything (every slot is restored into a
 * staging copy first). It then sets the clock (default: back to the
 * snapshot's instant), swaps the staged store in, and the modules' `onLoad`
 * hooks run with both in place (re-arming timers, rebuilding derived
 * state). A hook that throws puts the previous store and clock back. Every
 * refusal is a `SnapshotError` (the control plane's 400).
 *
 * The format is part of the package's contract: a change to it bumps
 * `SNAPSHOT_VERSION` and is a minor release marked behaviour change.
 */

import type { Clock } from "../core/clock.ts";
import { FakeHttpError, json } from "../core/errors.ts";
import type { ControlRouteDefinition } from "../core/module.ts";
import type { NextSignIn } from "../core/signin.ts";
import type { Store, StoreDump } from "../core/store.ts";

export const SNAPSHOT_FORMAT = "calendar-mocks/snapshot";
export const SNAPSHOT_VERSION = 1;

export interface Snapshot {
  format: typeof SNAPSHOT_FORMAT;
  version: typeof SNAPSHOT_VERSION;
  /** The virtual instant it was taken at, ISO-8601. */
  takenAt: string;
  clock: { nowMs: number; offsetMs: number };
  store: StoreDump;
}

/**
 * What an import does with the clock:
 * - `instant` (default): back to the snapshot's virtual instant, so
 *   week-relative state stays valid however long ago it was taken.
 * - `offset`: the snapshot's offset from real time (time has passed).
 * - `keep`: leave the clock as it is.
 */
export type SnapshotClockMode = "instant" | "offset" | "keep";

export interface ImportOptions {
  clock?: SnapshotClockMode;
}

export type SnapshotErrorCode = "invalid_snapshot" | "unsupported_snapshot_version";

export class SnapshotError extends Error {
  readonly code: SnapshotErrorCode;

  constructor(code: SnapshotErrorCode, message: string) {
    super(message);
    this.name = "SnapshotError";
    this.code = code;
  }
}

export interface SnapshotDeps {
  clock: Clock;
  store: Store;
  signIn: NextSignIn;
}

const CLOCK_MODES: readonly SnapshotClockMode[] = ["instant", "offset", "keep"];

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

export function exportSnapshot(deps: SnapshotDeps): Snapshot {
  const nowMs = deps.clock.now();
  return {
    format: SNAPSHOT_FORMAT,
    version: SNAPSHOT_VERSION,
    takenAt: new Date(nowMs).toISOString(),
    clock: { nowMs, offsetMs: deps.clock.offsetMs },
    store: deps.store.dump(),
  };
}

/** Checks a document is a snapshot this fake can load; throws `SnapshotError`. */
function validate(deps: SnapshotDeps, value: unknown): Snapshot {
  const invalid = (message: string) => new SnapshotError("invalid_snapshot", message);
  if (!isObj(value)) throw invalid("a snapshot is a JSON object");
  if (value.format !== SNAPSHOT_FORMAT) throw invalid(`not a ${SNAPSHOT_FORMAT} document (format ${JSON.stringify(value.format)})`);
  if (value.version !== SNAPSHOT_VERSION) {
    throw new SnapshotError(
      "unsupported_snapshot_version",
      `snapshot version ${JSON.stringify(value.version)} is not supported; this fake reads version ${SNAPSHOT_VERSION}`,
    );
  }
  const clock = value.clock;
  if (!isObj(clock) || !Number.isFinite(clock.nowMs) || !Number.isFinite(clock.offsetMs)) {
    throw invalid("clock must be {nowMs, offsetMs} numbers");
  }
  const store = value.store;
  if (
    !isObj(store) ||
    !isObj(store.ids) ||
    typeof store.ids.seed !== "string" ||
    !isObj(store.ids.counters) ||
    !isObj(store.directory) ||
    !Array.isArray(store.directory.tenants) ||
    !Array.isArray(store.directory.accounts) ||
    !isObj(store.slots)
  ) {
    throw invalid("store must be {ids, directory: {tenants, accounts}, slots}");
  }
  const known = new Set(deps.store.slotKeys());
  for (const key of Object.keys(store.slots)) {
    if (!known.has(key)) throw invalid(`slot ${key} is not defined by any mounted module`);
  }
  return value as unknown as Snapshot;
}

export function importSnapshot(deps: SnapshotDeps, value: unknown, options: ImportOptions = {}): void {
  const mode = options.clock ?? "instant";
  if (!CLOCK_MODES.includes(mode)) throw new SnapshotError("invalid_snapshot", `clock must be one of ${CLOCK_MODES.join(", ")}`);
  const snap = validate(deps, value);
  const fail = (err: unknown) => new SnapshotError("invalid_snapshot", err instanceof Error ? err.message : String(err));
  // Stage first: every slot restored into a copy, nothing changed yet.
  let commit: () => void;
  try {
    commit = deps.store.prepareLoad(structuredClone(snap.store));
  } catch (err) {
    throw fail(err);
  }
  const before = deps.store.dump();
  const offsetBefore = deps.clock.offsetMs;
  const setOffset = (offsetMs: number) => deps.clock.setInstant(deps.clock.now() - deps.clock.offsetMs + offsetMs);
  if (mode === "instant") deps.clock.setInstant(snap.clock.nowMs);
  else if (mode === "offset") setOffset(snap.clock.offsetMs);
  try {
    commit();
  } catch (err) {
    // An onLoad hook refused the imported state: put everything back.
    setOffset(offsetBefore);
    deps.store.rollback(before);
    throw fail(err);
  }
  deps.signIn.clear();
}

export function snapshotControlRoutes(deps: SnapshotDeps): ControlRouteDefinition[] {
  return [
    { method: "GET", path: "/__fake/snapshot", handler: () => json(exportSnapshot(deps)) },
    {
      method: "PUT",
      path: "/__fake/snapshot",
      handler: async ({ url, json: body }) => {
        for (const key of url.searchParams.keys()) {
          if (key !== "clock") throw new FakeHttpError(400, { error: "invalid_snapshot", message: `unknown parameter ${JSON.stringify(key)}` });
        }
        const clock = url.searchParams.get("clock") ?? undefined;
        try {
          importSnapshot(deps, await body(), clock === undefined ? {} : { clock: clock as SnapshotClockMode });
        } catch (err) {
          if (err instanceof SnapshotError) throw new FakeHttpError(400, { error: err.code, message: err.message });
          throw err;
        }
        return json({ ok: true, clock: deps.clock.toJSON() });
      },
    },
  ];
}
