/**
 * The Calendar module's quirks (see shared/quirks.ts for the framework):
 *
 * - `sync_token_gone`: an events list with a `syncToken` answers 410
 *   `fullSyncRequired`, whatever the token. Scoped by the calendar's owner.
 * - `throttle {status?, reason?, retry_after?, n?, every?}`: any Calendar
 *   route answers 429 (default) or 403 with a `usageLimits` reason
 *   (`rateLimitExceeded` default, `userRateLimitExceeded`, `quotaExceeded`,
 *   `dailyLimitExceeded`), or 503 `backendError`, with `Retry-After`
 *   instead of the handler (shared/throttle.ts). Scoped by the token's
 *   account.
 * - `hold_until_n {n, maxHoldMs?}`: reads (any GET, freeBusy) are answered
 *   only once `n` are waiting, or after `maxHoldMs` (shared/hold.ts).
 * - `calendar_write_rejected {status?, reason?, message?}`: an event insert
 *   answers 400 (or 422) `invalid` "Invalid attendee email.". Scoped by the
 *   calendar's owner.
 */

import type { FakeHttpError } from "../../core/errors.ts";
import type { RouteContext } from "../../core/router.ts";
import type { Account } from "../../core/store.ts";
import type { Quirks } from "../../shared/quirks.ts";
import { defineHoldUntilN } from "../../shared/hold.ts";
import { defineThrottle } from "../../shared/throttle.ts";
import type { GoogleBearerAuth } from "../oauth/bearer.ts";
import { apiError, fullSyncRequired } from "./wire.ts";

export const SYNC_TOKEN_GONE = "sync_token_gone";
export const WRITE_REJECTED = "calendar_write_rejected";

/** Google's `usageLimits` throttle reasons and their messages (the first is the default). */
const USAGE_LIMIT_REASONS: Record<string, string> = {
  rateLimitExceeded: "Rate Limit Exceeded",
  userRateLimitExceeded: "User Rate Limit Exceeded",
  quotaExceeded: "Calendar usage limits exceeded.",
  dailyLimitExceeded: "Daily Limit Exceeded",
};

interface RejectParams {
  [key: string]: number | string;
  status: 400 | 422;
  reason: string;
  message: string;
}

function rejectParams(raw: unknown): RejectParams {
  if (raw === undefined || raw === null) raw = {};
  if (typeof raw !== "object" || Array.isArray(raw)) throw new Error("params are {status?, reason?, message?}");
  const r = raw as Record<string, unknown>;
  const unknown = Object.keys(r).find((k) => !["status", "reason", "message"].includes(k));
  if (unknown !== undefined) throw new Error(`unknown param ${JSON.stringify(unknown)}: params are {status?, reason?, message?}`);
  const status = r.status ?? 400;
  if (status !== 400 && status !== 422) throw new Error("status is 400 or 422");
  const text = (name: string, v: unknown, fallback: string): string => {
    if (v === undefined) return fallback;
    if (typeof v !== "string" || v === "") throw new Error(`${name} must be a non-empty string`);
    return v;
  };
  return { status, reason: text("reason", r.reason, "invalid"), message: text("message", r.message, "Invalid attendee email.") };
}

export interface CalendarQuirks {
  /** Throws 410 `fullSyncRequired` when `sync_token_gone` applies to this sync-token read. */
  syncTokenGone(route: RouteContext, owner: Account | undefined): void;
  /** Throws the insert refusal when `calendar_write_rejected` applies. */
  writeRejected(route: RouteContext, owner: Account | undefined): void;
}

export function defineCalendarQuirks(q: Quirks, bearer: GoogleBearerAuth): CalendarQuirks {
  q.define({
    name: SYNC_TOKEN_GONE,
    description: "an events list with a syncToken answers 410 fullSyncRequired, as if Google had expired the token; scoped by the calendar's owner",
    cites:
      "Google Calendar API, 'Synchronize resources efficiently': the server may invalidate a sync token for various reasons, " +
      "including token expiration or changes in related ACLs, and answers 410; the client wipes its store and runs a full sync",
  });
  defineThrottle(q, {
    statuses: [429, 403, 503],
    reasons: { values: Object.keys(USAGE_LIMIT_REASONS), statuses: [429, 403] },
    description:
      "Calendar requests answer {status} (429, default, or 403, each with a usageLimits {reason}: rateLimitExceeded, default, " +
      "userRateLimitExceeded, quotaExceeded or dailyLimitExceeded; or 503 backendError) with Retry-After {retry_after}s instead of the handler: " +
      "every request, the first {n}, or the first {n} of every {every}; scoped by the token's account",
    cites:
      "Google Calendar API, 'Handle API errors' (403 usageLimits: rateLimitExceeded, userRateLimitExceeded, quotaExceeded, dailyLimitExceeded; " +
      "429 rateLimitExceeded; 500/503 backendError) and 'Manage quotas' (per-user rate limits; retry with exponential backoff)",
    refuse: (_route, { status, reason, retryAfter }) => {
      const err = reason !== null ? apiError(status, reason, USAGE_LIMIT_REASONS[reason]!, {}, "usageLimits") : apiError(503, "backendError", "Backend Error");
      return withRetryAfter(err, retryAfter);
    },
  });
  defineHoldUntilN(q, {
    what: "Calendar reads (any GET, and freeBusy queries)",
    cites:
      "Google Calendar API reads carry no isolation between callers: two clients that each read free time and then insert can both see the slot free " +
      "(a check-then-act race); the hold makes the overlap certain instead of a matter of timing",
    isRead: (route) => route.route === "freeBusy.query",
  });
  q.define<RejectParams>({
    name: WRITE_REJECTED,
    description:
      "an event insert answers {status} (400, default, or 422) with {reason} (default invalid) and {message} (default 'Invalid attendee email.'), " +
      "as Google refusing the event itself; scoped by the calendar's owner",
    cites:
      "Google Calendar API events.insert: the event is refused outright when an attendee address or a conference request " +
      "is one Google won't take (a 400 invalid); the reason and message are a best guess until a recording pins them",
    params: rejectParams,
  });
  q.resolveAccounts((route) => {
    try {
      return bearer(route.request).account;
    } catch {
      return undefined;
    }
  });

  const match = (route: RouteContext, owner: Account | undefined) => ({ account: owner ?? null, route: `${route.module}/${route.route}`, caller: route.caller });
  return {
    syncTokenGone(route, owner) {
      if (q.check(SYNC_TOKEN_GONE, match(route, owner)) !== undefined) throw fullSyncRequired();
    },
    writeRejected(route, owner) {
      const p = q.check<RejectParams>(WRITE_REJECTED, match(route, owner));
      if (p !== undefined) throw apiError(p.status, p.reason, p.message);
    },
  };
}

function withRetryAfter(err: FakeHttpError, seconds: number): Response {
  const res = err.toResponse();
  res.headers.set("retry-after", String(seconds));
  return res;
}
