/**
 * The `hold_until_n {n, maxHoldMs?}` quirk: a calendar read (a GET, a Google
 * `freeBusy` query, a Graph `getSchedule`) is answered only once `n`
 * matching reads are waiting, or after `maxHoldMs` real milliseconds
 * (default 5000) with however many are waiting. Each read runs its handler
 * first and holds its response, so every read of a group sees the calendar
 * as it stood before any of their callers could write. Then the next reads
 * form a new group. Writes pass straight through (they still count against
 * `times`; narrow with `scope.routes`).
 *
 * Like `throttle` (shared/throttle.ts), the params parser stamps each
 * activation's params with a fresh `slot` that keys its waiting group, per
 * defining module: reads on two modules never complete each other's `n`.
 */

import type { RouteContext } from "../core/router.ts";
import type { QuirkDefinition, Quirks } from "./quirks.ts";

export const HOLD_UNTIL_N = "hold_until_n";
const DEFAULT_MAX_HOLD_MS = 5000;

export interface HoldSettings {
  n: number;
  maxHoldMs: number;
}

/** One activation's normalised params: the settings and its waiting group's slot. */
export interface HoldParams extends HoldSettings {
  [key: string]: number;
  slot: number;
}

export function holdParams(raw: unknown): HoldSettings {
  const usage = "params are {n, maxHoldMs?}";
  if (raw === null || typeof raw !== "object" || Array.isArray(raw)) throw new Error(usage);
  const r = raw as Record<string, unknown>;
  const unknown = Object.keys(r).find((k) => k !== "n" && k !== "maxHoldMs");
  if (unknown !== undefined) throw new Error(`unknown param ${JSON.stringify(unknown)}: ${usage}`);
  if (typeof r.n !== "number" || !Number.isInteger(r.n) || r.n < 2) throw new Error("n must be an integer of at least 2");
  const maxHoldMs = r.maxHoldMs ?? DEFAULT_MAX_HOLD_MS;
  if (typeof maxHoldMs !== "number" || !Number.isInteger(maxHoldMs) || maxHoldMs < 1) throw new Error("maxHoldMs must be a positive integer");
  return { n: r.n, maxHoldMs };
}

interface Group {
  release: (() => void)[];
  timer: ReturnType<typeof setTimeout>;
}

export interface HoldOptions {
  /** What the module's reads are, for the description ("Calendar reads (events, freeBusy)"). */
  what: string;
  cites: string;
  /** Extra non-GET routes that are reads (`freeBusy.query`), by route name. */
  isRead?: (route: RouteContext) => boolean;
}

/** Defines `hold_until_n` on the calling module's read routes. */
export function defineHoldUntilN(q: Quirks, options: HoldOptions): void {
  let nextSlot = 1;
  const groups = new Map<number, Group>();
  const releaseAll = (slot: number) => {
    const g = groups.get(slot);
    if (!g) return;
    groups.delete(slot);
    clearTimeout(g.timer);
    for (const r of g.release) r();
  };
  const definition: QuirkDefinition<HoldParams> = {
    name: HOLD_UNTIL_N,
    description:
      `${options.what} are answered only once {n} matching reads are waiting, or after {maxHoldMs} real ms (default 5000) with those waiting, ` +
      "so concurrent readers overlap for certain; each runs its handler first and holds the response; writes pass through",
    cites: options.cites,
    params: (raw) => ({ ...holdParams(raw), slot: nextSlot++ }),
    intercept: async ({ route, params, next }) => {
      const read = route.request.method === "GET" || (options.isRead?.(route) ?? false);
      if (!read) return next();
      const response = await next();
      await new Promise<void>((resolve) => {
        let g = groups.get(params.slot);
        if (!g) {
          g = { release: [], timer: setTimeout(() => releaseAll(params.slot), params.maxHoldMs) };
          groups.set(params.slot, g);
        }
        g.release.push(resolve);
        if (g.release.length >= params.n) releaseAll(params.slot);
      });
      return response;
    },
  };
  q.define(definition);
}
