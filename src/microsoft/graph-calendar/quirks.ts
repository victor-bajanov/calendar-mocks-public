/**
 * The Graph calendar module's quirks (see shared/quirks.ts for the framework):
 *
 * - `sync_token_gone`: a `calendarView/delta` call with a `$deltatoken`
 *   answers 410 `SyncStateNotFound`, whatever the token. Scoped by the
 *   mailbox's owner.
 * - `throttle {status?, retry_after?, n?, every?}`: any route answers 429
 *   `TooManyRequests` (or 503 `ServiceNotAvailable`) with `Retry-After`
 *   instead of the handler (shared/throttle.ts). Scoped by the token's
 *   account.
 * - `hold_until_n {n, maxHoldMs?}`: reads (any GET) are answered only once
 *   `n` are waiting, or after `maxHoldMs` (shared/hold.ts).
 * - `calendar_write_rejected {status?, code?, message?}`: an event create
 *   answers 400 (or 422) `ErrorInvalidRecipients`. Scoped by the mailbox's
 *   owner.
 * - `msa_no_teams {code?, message?}`: an event create with
 *   `isOnlineMeeting: true` in a personal (MSA) mailbox answers 400
 *   `BadRequest`. A work mailbox is never affected. Scoped by the mailbox's
 *   owner.
 */

import type { ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import type { Account } from "../../core/store.ts";
import type { Quirks } from "../../shared/quirks.ts";
import { defineHoldUntilN } from "../../shared/hold.ts";
import { defineGraphThrottle } from "../entra/graph-throttle.ts";
import { graphError } from "../entra/graph-auth.ts";
import { identityOf } from "../entra/identity.ts";

export const SYNC_TOKEN_GONE = "sync_token_gone";
export const WRITE_REJECTED = "calendar_write_rejected";
export const MSA_NO_TEAMS = "msa_no_teams";

interface ErrorParams {
  [key: string]: number | string;
  status: number;
  code: string;
  message: string;
}

function errorParams(raw: unknown, allowed: readonly string[], defaults: ErrorParams): ErrorParams {
  if (raw === undefined || raw === null) raw = {};
  const shape = `{${allowed.map((k) => `${k}?`).join(", ")}}`;
  if (typeof raw !== "object" || Array.isArray(raw)) throw new Error(`params are ${shape}`);
  const r = raw as Record<string, unknown>;
  const unknown = Object.keys(r).find((k) => !allowed.includes(k));
  if (unknown !== undefined) throw new Error(`unknown param ${JSON.stringify(unknown)}: params are ${shape}`);
  const status = r.status ?? defaults.status;
  if (status !== 400 && status !== 422) throw new Error("status is 400 or 422");
  const text = (name: string, v: unknown, fallback: string): string => {
    if (v === undefined) return fallback;
    if (typeof v !== "string" || v === "") throw new Error(`${name} must be a non-empty string`);
    return v;
  };
  return { status, code: text("code", r.code, defaults.code), message: text("message", r.message, defaults.message) };
}

export interface GraphCalendarQuirks {
  /** Throws 410 `SyncStateNotFound` when `sync_token_gone` applies to this delta-token read. */
  syncTokenGone(route: RouteContext, owner: Account): void;
  /** Throws the create refusal when `msa_no_teams` or `calendar_write_rejected` applies. */
  createRejected(route: RouteContext, owner: Account, body: unknown): void;
}

export function defineGraphCalendarQuirks(ctx: ModuleContext, q: Quirks): GraphCalendarQuirks {
  q.define({
    name: SYNC_TOKEN_GONE,
    description: "a calendarView/delta call with a $deltatoken answers 410 SyncStateNotFound, as if Graph had dropped the sync state; scoped by the mailbox's owner",
    cites:
      "Microsoft Graph, 'Use delta query to track changes': a delta token can expire or the sync state be lost, and the service " +
      "answers 410 Gone (SyncStateNotFound / resyncRequired); the client restarts with an initial round",
  });
  defineGraphThrottle(ctx, q, "Graph calendar requests");
  defineHoldUntilN(q, {
    what: "Graph calendar reads (any GET: calendarView, events, delta)",
    cites:
      "Microsoft Graph calendar reads carry no isolation between callers: two clients that each read free time and then create can both see the slot free " +
      "(a check-then-act race); the hold makes the overlap certain instead of a matter of timing",
  });
  q.define<ErrorParams>({
    name: WRITE_REJECTED,
    description:
      "an event create answers {status} (400, default, or 422) with {code} (default ErrorInvalidRecipients) and {message}, " +
      "as Graph refusing the event itself; scoped by the mailbox's owner",
    cites:
      "Microsoft Graph create event: a create is refused outright when an attendee address or a meeting option is one the " +
      "mailbox won't take; the code and message are a best guess until a recording pins them",
    params: (raw) =>
      errorParams(raw, ["status", "code", "message"], { status: 400, code: "ErrorInvalidRecipients", message: "At least one recipient isn't valid." }),
  });
  q.define<ErrorParams>({
    name: MSA_NO_TEAMS,
    description:
      "an event create with isOnlineMeeting: true in a personal Microsoft account (MSA) mailbox answers 400 with {code} (default BadRequest) " +
      "and {message}: the mailbox has no Teams to host it. Work mailboxes are unaffected; scoped by the mailbox's owner",
    cites:
      "Microsoft Graph event resource: isOnlineMeeting with onlineMeetingProvider teamsForBusiness needs a Teams-enabled work or school " +
      "mailbox; a personal mailbox without Teams refuses the create with a 400 (code and message a best guess until a recording pins them)",
    params: (raw) =>
      errorParams(raw, ["code", "message"], { status: 400, code: "BadRequest", message: "Online meetings aren't available for this mailbox: teamsForBusiness needs a work or school account." }),
  });

  const match = (route: RouteContext, owner: Account) => ({ account: owner, route: `${route.module}/${route.route}`, caller: route.caller });
  return {
    syncTokenGone(route, owner) {
      if (q.check(SYNC_TOKEN_GONE, match(route, owner)) !== undefined) {
        throw graphError(ctx, route.request, 410, "SyncStateNotFound", "The sync state generation is not found. Please re-initialize sync.");
      }
    },
    createRejected(route, owner, body) {
      const online = body !== null && typeof body === "object" && (body as Record<string, unknown>).isOnlineMeeting === true;
      if (online && identityOf(ctx.directory, owner).msa) {
        const p = q.check<ErrorParams>(MSA_NO_TEAMS, match(route, owner));
        if (p !== undefined) throw graphError(ctx, route.request, p.status, p.code, p.message);
      }
      const p = q.check<ErrorParams>(WRITE_REJECTED, match(route, owner));
      if (p !== undefined) throw graphError(ctx, route.request, p.status, p.code, p.message);
    },
  };
}
