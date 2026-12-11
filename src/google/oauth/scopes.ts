/**
 * Google OAuth scope strings: the ones the fake models, the short aliases
 * Google expands (`email`, `profile`), and the "basic" sign-in scopes the
 * consent screen never lets a user untick.
 */

export const SCOPE_PREFIX = "https://www.googleapis.com/auth/";
export const OPENID = "openid";
export const USERINFO_EMAIL = `${SCOPE_PREFIX}userinfo.email`;
export const USERINFO_PROFILE = `${SCOPE_PREFIX}userinfo.profile`;

/** Google answers `email`/`profile` with the full URL form in every `scope` it returns. */
const ALIASES: Readonly<Record<string, string>> = { email: USERINFO_EMAIL, profile: USERINFO_PROFILE };

/** Sign-in scopes: always granted when requested, never unticked. */
export const BASIC_SCOPES: ReadonlySet<string> = new Set([OPENID, USERINFO_EMAIL, USERINFO_PROFILE]);

/**
 * Scopes the fake accepts. A Google API scope outside this list is a 501
 * (the fake doesn't model it), not an `invalid_scope`: Google would accept it.
 */
export const MODELLED_SCOPES: ReadonlySet<string> = new Set([
  ...BASIC_SCOPES,
  ...[
    "calendar",
    "calendar.readonly",
    "calendar.events",
    "calendar.events.readonly",
    "calendar.events.owned",
    "calendar.freebusy",
    "calendar.acls",
    "calendar.acls.readonly",
    "calendar.calendarlist",
    "calendar.calendarlist.readonly",
    "calendar.settings.readonly",
    "gmail.send",
    "gmail.readonly",
    "gmail.compose",
    "gmail.modify",
    "gmail.metadata",
    "gmail.settings.basic",
  ].map((s) => SCOPE_PREFIX + s),
]);

/** Prefixes of real Google scopes the fake doesn't model (a 501, not `invalid_scope`). */
const GOOGLE_SCOPE_PREFIXES = [SCOPE_PREFIX, "https://mail.google.com/"];

export function normaliseScope(scope: string): string {
  return ALIASES[scope] ?? scope;
}

export type ScopeParse =
  | { kind: "ok"; scopes: string[] }
  | { kind: "invalid"; invalid: string[] }
  | { kind: "unmodelled"; scope: string };

/** Parses a space-separated `scope` parameter: normalised, de-duplicated, in request order. */
export function parseScopes(raw: string): ScopeParse {
  const scopes: string[] = [];
  const invalid: string[] = [];
  for (const part of raw.split(/\s+/).filter((s) => s !== "")) {
    const scope = normaliseScope(part);
    if (!MODELLED_SCOPES.has(scope)) {
      if (GOOGLE_SCOPE_PREFIXES.some((p) => scope.startsWith(p))) return { kind: "unmodelled", scope };
      invalid.push(part);
      continue;
    }
    if (!scopes.includes(scope)) scopes.push(scope);
  }
  return invalid.length > 0 ? { kind: "invalid", invalid } : { kind: "ok", scopes };
}

/** `a` then whatever of `b` it lacks, preserving order. */
export function unionScopes(a: readonly string[], b: readonly string[]): string[] {
  return [...a, ...b.filter((s) => !a.includes(s))];
}
