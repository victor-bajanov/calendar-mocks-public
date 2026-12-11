/**
 * Microsoft accounts and tenants as Entra sees them, read from the shared
 * directory. Seed vocabulary (core `tenants` / `accounts` sections):
 *
 * - A work or school tenant: `{provider: "microsoft", kind: "entra", id:
 *   <tenant GUID>, domain, displayName}`. Its `domain` also works as the
 *   tenant segment of the endpoints.
 * - A work or school account: `{provider: "microsoft", address: <UPN>,
 *   tenant: <tenant id>, displayName}`. The subject is the object id (`oid`);
 *   one is minted when the seed gives none.
 * - A personal account (MSA): `tenant` omitted (or the consumer tenant's id)
 *   and `attributes.msa: true`. Its `tid` is always `CONSUMER_TENANT_ID`.
 *
 * Account `attributes` this module reads (all optional):
 *
 * - `mail` (string | null): what the id_token's `email` claim carries.
 *   Default: the address. `null`: no `email` claim (no mailbox).
 * - `xmsEdov` (boolean | null): the `xms_edov` (email domain owner verified)
 *   claim. Default `true` for work accounts, absent for personal ones;
 *   `null`: never emitted. `false` with a foreign `mail` models the "nOAuth"
 *   case: an admin-set, unverified address.
 * - `consent` ({withhold?: string[], decline?: boolean}): what the account
 *   does on the consent screen. `withhold` lists scopes it never grants
 *   (partial consent; same spellings as a request's `scope`); `decline`
 *   refuses the consent screen whenever it would be shown.
 * - `msa` (boolean): see above.
 */

import type { Account, Directory, Tenant } from "../../core/store.ts";
import { CONSUMER_TENANT_ID, MICROSOFT_PROVIDER } from "./constants.ts";

export interface EntraIdentity {
  account: Account;
  /** Tenant id (`tid`). */
  tid: string;
  /** Object id (`oid`): the account's directory subject. */
  oid: string;
  /** A personal Microsoft account. */
  msa: boolean;
  /** The work or school tenant, null for a personal account. */
  tenant: Tenant | null;
}

export interface ConsentPolicy {
  withhold: string[];
  decline: boolean;
}

/** A misconfigured seed: the fake answers 500 so the run fails loudly. */
function misconfigured(account: Account, message: string): Error {
  return new Error(`microsoft account ${account.address}: ${message}`);
}

export function identityOf(directory: Directory, account: Account): EntraIdentity {
  const msaFlag = account.attributes.msa;
  if (msaFlag !== undefined && typeof msaFlag !== "boolean") throw misconfigured(account, "attributes.msa must be a boolean");
  if (account.tenant === null || account.tenant.toLowerCase() === CONSUMER_TENANT_ID) {
    if (account.tenant === null && msaFlag !== true) {
      throw misconfigured(account, "it has no tenant: give it one, or set attributes.msa: true for a personal account");
    }
    return { account, tid: CONSUMER_TENANT_ID, oid: account.subject, msa: true, tenant: null };
  }
  if (msaFlag === true) throw misconfigured(account, `attributes.msa is true but its tenant is ${account.tenant}`);
  const tenant = directory.getTenant(account.tenant) ?? null;
  return { account, tid: account.tenant, oid: account.subject, msa: false, tenant };
}

/**
 * The mailbox's primary SMTP address: the `mail` attribute, else the address
 * (the UPN). Exchange stamps it on what the mailbox sends and organises
 * (a message's From and Sender, an event's organizer); the UPN is what
 * sign-in and the directory's `userPrincipalName` carry.
 */
export function mailOf(account: Account): string {
  const mail = account.attributes.mail;
  return typeof mail === "string" ? mail : account.address;
}

/** The `email` claim, or null for none. */
export function emailClaim(account: Account): string | null {
  const mail = account.attributes.mail;
  if (mail === undefined) return account.address;
  if (mail === null || typeof mail === "string") return mail;
  throw misconfigured(account, "attributes.mail must be a string or null");
}

/** The `xms_edov` claim, or undefined to leave it out. */
export function edovClaim(identity: EntraIdentity): boolean | undefined {
  const v = identity.account.attributes.xmsEdov;
  if (v === undefined) return identity.msa ? undefined : true;
  if (v === null) return undefined;
  if (typeof v === "boolean") return v;
  throw misconfigured(identity.account, "attributes.xmsEdov must be a boolean or null");
}

export function consentPolicy(account: Account): ConsentPolicy {
  const c = account.attributes.consent;
  if (c === undefined) return { withhold: [], decline: false };
  const ok =
    c !== null &&
    typeof c === "object" &&
    !Array.isArray(c) &&
    Object.keys(c).every((k) => k === "withhold" || k === "decline") &&
    (c.withhold === undefined || (Array.isArray(c.withhold) && c.withhold.every((s) => typeof s === "string"))) &&
    (c.decline === undefined || typeof c.decline === "boolean");
  if (!ok) throw misconfigured(account, "attributes.consent must be {withhold?: string[], decline?: boolean}");
  const obj = c as { withhold?: string[]; decline?: boolean };
  return { withhold: obj.withhold ?? [], decline: obj.decline ?? false };
}

/** The `{tenant}` path segment of an endpoint, resolved. */
export type TenantSegment =
  | { kind: "common" | "organizations" | "consumers"; raw: string }
  | { kind: "tenant"; raw: string; tenant: Tenant };

/** Resolves a tenant segment, or null when no such tenant exists. */
export function resolveSegment(directory: Directory, raw: string): TenantSegment | null {
  const lower = raw.toLowerCase();
  if (lower === "common" || lower === "organizations" || lower === "consumers") return { kind: lower, raw };
  if (lower === CONSUMER_TENANT_ID) return { kind: "consumers", raw };
  for (const tenant of directory.tenants()) {
    if (tenant.provider !== MICROSOFT_PROVIDER) continue;
    if (tenant.id.toLowerCase() === lower || tenant.domain === lower) return { kind: "tenant", raw, tenant };
  }
  return null;
}

/** Why a segment doesn't admit an account (an AADSTS code and message), or null when it does. */
export function segmentRefusal(segment: TenantSegment, identity: EntraIdentity, clientId: string): { code: number; message: string } | null {
  const who = identity.account.address;
  const notInTenant = (tenantName: string) => ({
    code: 50020,
    message: `User account '${who}' from identity provider 'https://sts.windows.net/${identity.tid}/' does not exist in tenant '${tenantName}' and cannot access the application '${clientId}' in that tenant. The account needs to be added as an external user in the tenant first.`,
  });
  switch (segment.kind) {
    case "common":
      return null;
    case "organizations":
      return identity.msa ? personalNotSupported(who) : null;
    case "consumers":
      return identity.msa ? null : notInTenant("Microsoft Accounts");
    case "tenant":
      return identity.tid === segment.tenant.id ? null : notInTenant(segment.tenant.displayName ?? segment.tenant.id);
  }
}

export function personalNotSupported(who: string): { code: number; message: string } {
  return {
    code: 500200,
    message: `User account '${who}' is a personal Microsoft account. Personal Microsoft accounts are not supported for this application unless explicitly invited to an organization.`,
  };
}
