/**
 * Scope parsing for the v2.0 endpoint. A request's `scope` mixes the OpenID
 * Connect scopes and Microsoft Graph delegated permissions, the latter either
 * in full form (`https://graph.microsoft.com/Calendars.ReadWrite`) or short
 * (`Calendars.ReadWrite`, which Entra reads as Graph). Matching is
 * case-insensitive; the fake keeps each permission's canonical spelling.
 *
 * Only Graph is modelled as a resource. Another resource, `.default`, or a
 * Graph permission outside the known list is a 501: the fake can't tell a
 * real permission it doesn't model from a typo.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import { GRAPH_APP_ID, GRAPH_RESOURCE } from "./constants.ts";

export const OIDC_SCOPES: readonly string[] = ["openid", "profile", "email", "offline_access"];

/** Graph delegated permissions the fake accepts by default. */
export const GRAPH_PERMISSIONS: readonly string[] = [
  "User.Read",
  "User.ReadBasic.All",
  "User.Read.All",
  "Calendars.Read",
  "Calendars.ReadBasic",
  "Calendars.ReadWrite",
  "Calendars.Read.Shared",
  "Calendars.ReadWrite.Shared",
  "Mail.Read",
  "Mail.ReadBasic",
  "Mail.ReadWrite",
  "Mail.Send",
  "Mail.Send.Shared",
  "MailboxSettings.Read",
  "MailboxSettings.ReadWrite",
];

const RESOURCE_PREFIXES = [`${GRAPH_RESOURCE}/`, `${GRAPH_APP_ID}/`];

export function isOidcScope(scope: string): boolean {
  return OIDC_SCOPES.includes(scope);
}

/** A Graph permission or OIDC scope in the form a token response echoes. */
export function echoForm(scope: string): string {
  return isOidcScope(scope) ? scope : `${GRAPH_RESOURCE}/${scope}`;
}

export class ScopeCatalogue {
  readonly #byLower = new Map<string, string>();

  constructor(extraPermissions: readonly string[] = []) {
    for (const s of [...OIDC_SCOPES, ...GRAPH_PERMISSIONS, ...extraPermissions]) this.#byLower.set(s.toLowerCase(), s);
  }

  /**
   * Parses a space-separated scope list into canonical names, deduplicated,
   * in request order. Throws `FakeUnimplementedError` for a scope it doesn't
   * model.
   */
  parse(raw: string): string[] {
    const out: string[] = [];
    for (const token of raw.split(/\s+/).filter(Boolean)) {
      const canonical = this.canonical(token);
      if (!out.includes(canonical)) out.push(canonical);
    }
    return out;
  }

  canonical(token: string): string {
    const prefix = RESOURCE_PREFIXES.find((p) => token.toLowerCase().startsWith(p.toLowerCase()));
    const name = prefix === undefined ? token : token.slice(prefix.length);
    if (name.includes("/")) {
      throw new FakeUnimplementedError({ what: `scope ${JSON.stringify(token)}: only Microsoft Graph is modelled as a resource` });
    }
    const known = this.#byLower.get(name.toLowerCase());
    if (known !== undefined) return known;
    if (name.toLowerCase() === ".default") {
      throw new FakeUnimplementedError({ what: `scope ${JSON.stringify(token)}: .default (static permissions) isn't modelled` });
    }
    const permissions = [...this.#byLower.values()].filter((s) => !isOidcScope(s));
    throw new FakeUnimplementedError({
      what: `scope ${JSON.stringify(token)}: only these Microsoft Graph delegated permissions are modelled: ${permissions.join(", ")}`,
    });
  }
}
