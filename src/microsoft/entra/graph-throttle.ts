/**
 * Graph's `throttle` quirk, for any Graph module (graph-calendar,
 * graph-directory, graph-attendees): the module's routes answer 429
 * `TooManyRequests` (default) or 503 `ServiceNotAvailable` with
 * `Retry-After` instead of the handler, in the burst pattern of
 * shared/throttle.ts. Graph has no Google-style reason, so `reason` is
 * refused. Also registers the module's quirk account resolver (the
 * bearer token's account), so `scope.accounts` matches the caller; a module
 * that calls this must not register another.
 */

import type { ModuleContext } from "../../core/module.ts";
import type { Quirks } from "../../shared/quirks.ts";
import { defineThrottle } from "../../shared/throttle.ts";
import { authenticateGraphRequest, graphError } from "./graph-auth.ts";

/** Defines `throttle` on the calling module's routes; `what` names them in the description ("Graph calendar requests"). */
export function defineGraphThrottle(ctx: ModuleContext, q: Quirks, what: string): void {
  defineThrottle(q, {
    statuses: [429, 503],
    description:
      `${what} answer {status} (429 TooManyRequests, default, or 503 ServiceNotAvailable) with Retry-After {retry_after}s instead of the handler: ` +
      "every request, the first {n}, or the first {n} of every {every}; scoped by the token's account",
    cites:
      "Microsoft Graph throttling guidance (429 Too Many Requests and 503 Service Unavailable, each with a Retry-After header; " +
      "Outlook service limits per app and mailbox)",
    refuse: (route, { status, retryAfter }) => {
      const headers = { "retry-after": String(retryAfter) };
      return (
        status === 429
          ? graphError(ctx, route.request, 429, "TooManyRequests", "Please retry again later.", headers)
          : graphError(ctx, route.request, 503, "ServiceNotAvailable", "The service is temporarily unavailable. Please retry later.", headers)
      ).toResponse();
    },
  });
  q.resolveAccounts((route) => {
    try {
      return authenticateGraphRequest(ctx, route.request).account;
    } catch {
      return undefined;
    }
  });
}
