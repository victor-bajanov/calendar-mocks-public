/**
 * The `throttle` quirk's provider-neutral half: its params and its burst
 * pattern. Each provider module defines `throttle` on its own routes with
 * `defineThrottle(q, {statuses, reasons?, cites, refuse})`, supplying the
 * statuses and reasons its provider uses and its own error body (Google's
 * `usageLimits` envelope, Graph's `TooManyRequests`/`ServiceNotAvailable`).
 *
 * Params `{status?, reason?, retry_after?, n?, every?}`:
 * - `status`: one of the provider's throttle statuses (the first is the
 *   default).
 * - `reason`: only where the provider has them (Google): one of its reasons
 *   for the statuses that carry one (default: its first).
 * - `retry_after`: the `Retry-After` header, whole seconds (default 1).
 * - `n`: how many matching requests a burst refuses. Absent: every one.
 * - `every`: the burst repeats every `every` matching requests (more than
 *   `n`): the first `n` of each cycle are refused. Absent: one burst.
 *
 * The pattern counts the requests one activation matched in one module, so
 * it needs a counter per activation. The framework hands an intercept only
 * its params, so the params parser stamps each activation's normalised
 * params with a fresh `slot` number that keys the counter: setting the
 * quirks again starts every count from zero. Like `times`, the counts are
 * run configuration, so reset and snapshot import keep them.
 */

import type { RouteContext } from "../core/router.ts";
import type { QuirkDefinition, Quirks } from "./quirks.ts";

/** Validated `throttle` params. */
export interface ThrottleSettings {
  status: number;
  /** The provider's reason, or null where the status (or provider) has none. */
  reason: string | null;
  retry_after: number;
  n: number | null;
  every: number | null;
}

/** One activation's normalised params: the settings and its counter's slot. */
export interface ThrottleParams extends ThrottleSettings {
  [key: string]: number | string | null;
  slot: number;
}

export interface ThrottleShape {
  /** The statuses the provider throttles with; the first is the default. */
  statuses: readonly number[];
  /** The provider's reasons (the first is the default) and the statuses that carry one. */
  reasons?: { values: readonly string[]; statuses: readonly number[] };
}

function positiveInt(name: string, v: unknown): number {
  if (typeof v !== "number" || !Number.isInteger(v) || v < 1) throw new Error(`${name} must be a positive integer`);
  return v;
}

/** Validates raw `throttle` params (without the slot) against a provider's shape. */
export function throttleParams(raw: unknown, shape: ThrottleShape): ThrottleSettings {
  const keys = ["status", ...(shape.reasons ? ["reason"] : []), "retry_after", "n", "every"];
  const usage = `params are {${keys.map((k) => `${k}?`).join(", ")}}`;
  if (raw === undefined || raw === null) raw = {};
  if (typeof raw !== "object" || Array.isArray(raw)) throw new Error(usage);
  const r = raw as Record<string, unknown>;
  const unknown = Object.keys(r).find((k) => !keys.includes(k));
  if (unknown !== undefined) throw new Error(`unknown param ${JSON.stringify(unknown)}: ${usage}`);
  const status = r.status ?? shape.statuses[0];
  if (typeof status !== "number" || !shape.statuses.includes(status)) throw new Error(`status is one of ${shape.statuses.join(", ")}`);
  let reason: string | null = null;
  if (shape.reasons && shape.reasons.statuses.includes(status)) {
    reason = (r.reason ?? shape.reasons.values[0]) as string;
    if (!shape.reasons.values.includes(reason)) throw new Error(`reason is one of ${shape.reasons.values.join(", ")}`);
  } else if (r.reason !== undefined) {
    throw new Error(`a ${status} carries no reason`);
  }
  const retryAfter = r.retry_after ?? 1;
  if (typeof retryAfter !== "number" || !Number.isInteger(retryAfter) || retryAfter < 0) throw new Error("retry_after must be a non-negative integer (seconds)");
  const n = r.n === undefined ? null : positiveInt("n", r.n);
  const every = r.every === undefined ? null : positiveInt("every", r.every);
  if (every !== null && (n === null || every <= n)) throw new Error("every needs n, and must be more than n");
  return { status, reason, retry_after: retryAfter, n, every };
}

export interface ThrottleOptions extends ThrottleShape {
  description: string;
  cites: string;
  /** The provider's refusal for `status` (and `reason`, when it has one), with `Retry-After: retryAfter`. */
  refuse: (route: RouteContext, settings: { status: number; reason: string | null; retryAfter: number }) => Response;
}

/** Defines `throttle` for the calling module's routes. */
export function defineThrottle(q: Quirks, options: ThrottleOptions): void {
  let nextSlot = 1;
  const counts = new Map<number, number>();
  const definition: QuirkDefinition<ThrottleParams> = {
    name: "throttle",
    description: options.description,
    cites: options.cites,
    params: (raw) => ({ ...throttleParams(raw, options), slot: nextSlot++ }),
    intercept: async ({ route, params, next }) => {
      const at = counts.get(params.slot) ?? 0;
      counts.set(params.slot, at + 1);
      const refused = params.n === null || (params.every === null ? at < params.n : at % params.every < params.n);
      return refused ? options.refuse(route, { status: params.status, reason: params.reason, retryAfter: params.retry_after }) : next();
    },
  };
  q.define(definition);
}
