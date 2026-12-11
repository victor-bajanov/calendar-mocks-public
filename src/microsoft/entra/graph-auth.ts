/**
 * Bearer authentication for the Microsoft Graph modules. A Graph route calls
 * `authenticateGraphRequest(ctx, request)` with its own `ModuleContext` and
 * gets the account, tenant, app and delegated scopes behind the token, or a
 * thrown 401 in Graph's `InvalidAuthenticationToken` shape.
 *
 * Stateless by design: an access token is a self-describing JWT the Entra
 * module fake-signed with the store's id seed (see jwt.ts), so this needs
 * only the clock, the directory and the seed, never the Entra module's
 * state. As on the real service, an access token stays valid until it
 * expires, whatever happens to the refresh token that minted it; it stops
 * working once its account is gone or the store is reset under another seed.
 */

import type { Clock } from "../../core/clock.ts";
import { FakeHttpError } from "../../core/errors.ts";
import type { IdGenerator } from "../../core/ids.ts";
import type { Account, Directory } from "../../core/store.ts";
import { GRAPH_APP_ID, MICROSOFT_PROVIDER } from "./constants.ts";
import { identityOf } from "./identity.ts";
import { verifyFakeJwt } from "./jwt.ts";

export interface GraphAuthDeps {
  readonly clock: Clock;
  readonly directory: Directory;
  readonly ids: IdGenerator;
}

export interface GraphPrincipal {
  /** The signed-in account, as the directory holds it now (renames followed). */
  account: Account;
  tenantId: string;
  oid: string;
  /** A personal Microsoft account. */
  msa: boolean;
  /** The application the token was issued to. */
  clientId: string;
  /** Delegated scopes (`scp`), canonical short names, e.g. "Calendars.ReadWrite". */
  scopes: string[];
}

const WWW_AUTHENTICATE = `Bearer realm="", authorization_uri="https://login.microsoftonline.com/common/oauth2/authorize", client_id="${GRAPH_APP_ID}"`;

/** A Graph error response, thrown, in Graph's `{error: {code, message, innerError}}` shape. */
export function graphError(
  deps: Pick<GraphAuthDeps, "clock" | "ids">,
  request: Request,
  status: number,
  code: string,
  message: string,
  headers?: Record<string, string>,
): FakeHttpError {
  const requestId = deps.ids.uuid("graph.request");
  return new FakeHttpError(
    status,
    {
      error: {
        code,
        message,
        innerError: {
          date: deps.clock.iso().slice(0, 19),
          "request-id": requestId,
          "client-request-id": request.headers.get("client-request-id") ?? requestId,
        },
      },
    },
    headers,
  );
}

export function authenticateGraphRequest(deps: GraphAuthDeps, request: Request): GraphPrincipal {
  const fail = (message: string) =>
    graphError(deps, request, 401, "InvalidAuthenticationToken", message, { "www-authenticate": WWW_AUTHENTICATE });
  const match = /^bearer\s+(.*)$/i.exec(request.headers.get("authorization")?.trim() ?? "");
  const token = match?.[1]?.trim() ?? "";
  if (token === "") throw fail("Access token is empty.");
  const verified = verifyFakeJwt(deps.ids.seed, token);
  if (!verified.ok) {
    throw fail(
      verified.reason === "malformed"
        ? "IDX14100: JWT is not well formed, there are no dots (.).\nThe token needs to be in JWS or JWE Compact Serialization Format."
        : "Access token validation failure. Invalid signature.",
    );
  }
  const claims = verified.payload;
  if (claims.aud !== GRAPH_APP_ID) throw fail("Access token validation failure. Invalid audience.");
  const nowS = deps.clock.now() / 1000;
  if (typeof claims.exp !== "number" || nowS >= claims.exp) throw fail("Lifetime validation failed, the token is expired.");
  if (typeof claims.nbf === "number" && nowS < claims.nbf) throw fail("Lifetime validation failed, the token is not yet valid.");
  const { oid, tid, appid, scp } = claims;
  if (typeof oid !== "string" || typeof tid !== "string" || typeof appid !== "string" || typeof scp !== "string") {
    throw fail("Access token validation failure.");
  }
  const account = deps.directory.findBySubject(MICROSOFT_PROVIDER, oid);
  const identity = account ? identityOf(deps.directory, account) : null;
  if (!identity || identity.tid !== tid) {
    throw fail("Access token validation failure. The user or the tenant the token was issued for no longer exists.");
  }
  return { account: identity.account, tenantId: tid, oid, msa: identity.msa, clientId: appid, scopes: scp.split(" ").filter(Boolean) };
}

/**
 * Refuses a principal holding none of `anyOf` (case-insensitive), by default
 * with Outlook's 403 `ErrorAccessDenied`. Directory routes pass their own
 * code and message (`Authorization_RequestDenied`, ...).
 */
export function requireGraphScope(
  deps: Pick<GraphAuthDeps, "clock" | "ids">,
  request: Request,
  principal: GraphPrincipal,
  anyOf: readonly string[],
  options: { code?: string; message?: string } = {},
): void {
  const held = new Set(principal.scopes.map((s) => s.toLowerCase()));
  if (anyOf.some((s) => held.has(s.toLowerCase()))) return;
  throw graphError(
    deps,
    request,
    403,
    options.code ?? "ErrorAccessDenied",
    options.message ?? "Access is denied. Check credentials and try again.",
  );
}
