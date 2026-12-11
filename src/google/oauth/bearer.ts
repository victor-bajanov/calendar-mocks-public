/**
 * Bearer authentication for the other Google modules (Calendar, Gmail...):
 * turns a request's `Authorization: Bearer <access token>` into the account
 * and granted scopes, or throws the Google API's own 401/403.
 *
 * The OAuth module registers its token lookup against the fake's store when
 * it is set up; `googleBearer(ctx)` resolves it at request time, so modules
 * can be mounted in any order. A fake without the OAuth module mounted
 * answers such requests with a 500 naming it.
 */

import type { ModuleContext } from "../../core/module.ts";
import type { Account, Store } from "../../core/store.ts";
import { googleApiMethod, insufficientScope, invalidCredentials, loginRequired } from "./wire.ts";

export interface GoogleBearerIdentity {
  account: Account;
  /** Every scope the token was issued with. */
  scopes: string[];
  clientId: string;
  token: string;
}

export interface GoogleBearerOptions {
  /**
   * The scopes any one of which authorises the call (e.g. `calendar` or
   * `calendar.events`). Omitted: any valid token will do.
   */
  anyOf?: readonly string[];
}

export type GoogleBearerAuth = (request: Request, options?: GoogleBearerOptions) => GoogleBearerIdentity;

type Lookup = (token: string) => Omit<GoogleBearerIdentity, "token"> | undefined;

const lookups = new WeakMap<Store, Lookup>();

/** Called by the OAuth module's setup. */
export function registerTokenLookup(store: Store, lookup: Lookup): void {
  lookups.set(store, lookup);
}

/** The `Bearer` token of a request, or null when there is none. */
export function bearerToken(request: Request): string | null {
  const m = /^Bearer\s+(\S+)\s*$/i.exec(request.headers.get("authorization") ?? "");
  return m ? m[1]! : null;
}

export function googleBearer(ctx: Pick<ModuleContext, "store">): GoogleBearerAuth {
  return (request, options = {}) => {
    const lookup = lookups.get(ctx.store);
    if (!lookup) throw new Error("Google bearer authentication needs the google.oauth module mounted");
    const header = request.headers.get("authorization");
    if (header === null) throw loginRequired();
    const token = bearerToken(request);
    const found = token === null ? undefined : lookup(token);
    if (!found || token === null) throw invalidCredentials();
    const anyOf = options.anyOf;
    if (anyOf && anyOf.length > 0 && !anyOf.some((s) => found.scopes.includes(s))) throw insufficientScope(anyOf, googleApiMethod(request));
    return { ...found, token };
  };
}
