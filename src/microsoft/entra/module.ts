/**
 * The Entra module: the Microsoft identity platform's v2.0 authorization
 * code flow at `login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize`
 * and `/token`, headless.
 *
 * - **authorize** (GET) auto-approves the account named by `login_hint`, or
 *   else the control plane's next sign-in (`PUT /__fake/next-sign-in`).
 *   With neither it answers 501: there is no interactive sign-in page. It
 *   validates the tenant segment, client, redirect URI (Entra's own error
 *   page, never a redirect, when either is wrong), `response_type=code`,
 *   `response_mode`, `scope`, PKCE, `prompt`, the app's `signInAudience`,
 *   and the account's consent policy, then redirects with `code`, `state`
 *   and `session_state`.
 * - **token** (POST, form) redeems a code (single use, ten minutes, PKCE and
 *   redirect URI checked) or a refresh token. Refresh tokens **rotate**: each
 *   use returns a new one, and, as on the live service, the old one keeps
 *   working until it expires (90 days) or its grant is revoked, so two
 *   concurrent refreshes with one token both succeed. Errors are Entra's
 *   `{error, error_description: "AADSTS…", error_codes, …}`.
 * - **`POST /__fake/entra/revoke`** `{address, clientId?}` revokes an
 *   account's grant (one app's, or every app's): its refresh tokens answer
 *   `invalid_grant` AADSTS50173, as does any code issued before it and
 *   not yet redeemed, and its consent is gone. Issued access tokens stay
 *   valid until they expire, as on the live service.
 *
 * Quirks (scoped by the signing-in or refreshing account; routes
 * `entra/authorize`, `entra/token`):
 * - `refresh_invalid_grant`: a refresh answers `invalid_grant` AADSTS50173
 *   (the grant revoked), leaving the stored grant as it is.
 * - `refresh_interaction_required`: a refresh answers `interaction_required`
 *   AADSTS50076 (MFA or a Conditional Access policy now applies).
 * - `partial_scope_grant {scopes}`: when the consent screen shows, the user
 *   withholds `scopes`, so the code, token response, access token `scp`,
 *   id_token and the recorded consent lack them. Scopes Entra doesn't model
 *   (another provider's) are ignored.
 *
 * Seed: the core `tenants` and `accounts` sections (vocabulary in
 * identity.ts) and this module's `entra` section, which registers apps:
 *
 * ```json
 * {"entra": {"applications": [{"clientId": "…", "clientSecret": "…",
 *   "redirectUris": ["http://127.0.0.1:9000/callback"],
 *   "signInAudience": "AzureADandPersonalMicrosoftAccount"}]}}
 * ```
 *
 * `clientSecret` omitted or null registers a public client. Loopback `http`
 * redirect URIs match on any port, as in Entra. Tokens are JWTs (jwt.ts);
 * Graph modules check a bearer token with `authenticateGraphRequest`.
 */

import { isLoopbackHost } from "../../core/control.ts";
import { quirks, type Quirks } from "../../shared/quirks.ts";
import { FakeHttpError, FakeUnimplementedError, json } from "../../core/errors.ts";
import { ALPHABETS, IdGenerator } from "../../core/ids.ts";
import { defineModule, type FakeModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import type { Account } from "../../core/store.ts";
import {
  ACCESS_TOKEN_LIFETIME_S,
  CODE_LIFETIME_MS,
  CONSUMER_TENANT_ID,
  ENTRA_LOGIN_HOST,
  GRAPH_APP_ID,
  ID_TOKEN_LIFETIME_S,
  MICROSOFT_PROVIDER,
  REFRESH_TOKEN_LIFETIME_MS,
  SIGN_IN_AUDIENCES,
  type SignInAudience,
} from "./constants.ts";
import {
  consentPolicy,
  edovClaim,
  emailClaim,
  identityOf,
  personalNotSupported,
  resolveSegment,
  segmentRefusal,
  type EntraIdentity,
  type TenantSegment,
} from "./identity.ts";
import { signFakeJwt } from "./jwt.ts";
import { errorPage, redirectError, respondToApp, tokenError, type RedirectTarget, type ResponseMode } from "./responses.ts";
import { echoForm, isOidcScope, ScopeCatalogue } from "./scopes.ts";

export interface EntraApplication {
  clientId: string;
  /** null: a public client (no secret may be presented). */
  clientSecret: string | null;
  redirectUris: string[];
  signInAudience: SignInAudience;
  displayName: string | null;
}

interface CodeRecord {
  clientId: string;
  oid: string;
  redirectUri: string;
  scopes: string[];
  nonce: string | null;
  pkce: { challenge: string; method: "S256" | "plain" } | null;
  issuedAtMs: number;
  expiresAtMs: number;
  redeemed: boolean;
  /** Set by `POST /__fake/entra/revoke` on a code not yet redeemed. */
  revoked?: boolean;
}

interface RefreshRecord {
  clientId: string;
  oid: string;
  scopes: string[];
  issuedAtMs: number;
  expiresAtMs: number;
  /** Set by `POST /__fake/entra/revoke`. Use never revokes a refresh token. */
  revoked: boolean;
}

export interface EntraState {
  applications: Record<string, EntraApplication>;
  codes: Record<string, CodeRecord>;
  refreshTokens: Record<string, RefreshRecord>;
  /** Consented scopes per `<clientId> <oid>`, canonical names. */
  consents: Record<string, string[]>;
}

export interface EntraOptions {
  /** Graph delegated permissions to accept beyond the built-in list. */
  graphPermissions?: readonly string[];
}

const TENANT_PATH = "/:tenant/oauth2/v2.0";
const AUTHORIZE_QUERY = [
  "client_id",
  "redirect_uri",
  "response_type",
  "response_mode",
  "scope",
  "state",
  "prompt",
  "login_hint",
  "nonce",
  "code_challenge",
  "code_challenge_method",
] as const;
const PROMPTS = ["login", "none", "consent", "select_account"];
const RESPONSE_MODES: readonly ResponseMode[] = ["query", "fragment", "form_post"];
/** Real response types other than `code` (sorted), which the fake doesn't model. */
const UNMODELLED_RESPONSE_TYPES = new Set(["token", "id_token", "code id_token", "code token", "id_token token", "code id_token token"]);
const UNMODELLED_GRANTS = new Set([
  "client_credentials",
  "password",
  "urn:ietf:params:oauth:grant-type:device_code",
  "urn:ietf:params:oauth:grant-type:jwt-bearer",
  "urn:ietf:params:oauth:grant-type:saml1_1-bearer",
  "urn:ietf:params:oauth:grant-type:saml2-bearer",
  "urn:ietf:params:oauth:grant-type:token-exchange",
]);
const TOKEN_FIELDS = {
  authorization_code: ["grant_type", "client_id", "client_secret", "code", "redirect_uri", "code_verifier", "scope"],
  refresh_token: ["grant_type", "client_id", "client_secret", "refresh_token", "scope"],
} as const;

const missingParameter = (name: string) => `The request body must contain the following parameter: '${name}'.`;

function own<T>(record: Record<string, T>, key: string): T | undefined {
  return Object.hasOwn(record, key) ? record[key] : undefined;
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function parseApplications(value: unknown, existing: Record<string, EntraApplication>): EntraApplication[] {
  if (!isObject(value)) throw new Error("entra must be an object");
  for (const key of Object.keys(value)) {
    if (key !== "applications") throw new Error(`entra: unknown field ${JSON.stringify(key)}`);
  }
  const list = value.applications ?? [];
  if (!Array.isArray(list)) throw new Error("entra.applications must be a list");
  const seen = new Set<string>();
  return list.map((raw, i) => {
    const where = `entra.applications[${i}]`;
    if (!isObject(raw)) throw new Error(`${where} must be an object`);
    for (const key of Object.keys(raw)) {
      if (!["clientId", "clientSecret", "redirectUris", "signInAudience", "displayName"].includes(key)) {
        throw new Error(`${where}: unknown field ${JSON.stringify(key)}`);
      }
    }
    const { clientId, clientSecret, redirectUris, signInAudience, displayName } = raw;
    if (typeof clientId !== "string" || clientId === "") throw new Error(`${where}: clientId must be a non-empty string`);
    if (seen.has(clientId) || Object.hasOwn(existing, clientId)) throw new Error(`${where}: client ${clientId} is already registered`);
    seen.add(clientId);
    if (clientSecret !== undefined && clientSecret !== null && typeof clientSecret !== "string") {
      throw new Error(`${where}: clientSecret must be a string or null`);
    }
    if (!Array.isArray(redirectUris) || redirectUris.length === 0) throw new Error(`${where}: redirectUris must be a non-empty list`);
    for (const uri of redirectUris) {
      if (typeof uri !== "string" || !URL.canParse(uri)) throw new Error(`${where}: redirect URI ${JSON.stringify(uri)} isn't an absolute URL`);
    }
    if (signInAudience !== undefined && !(SIGN_IN_AUDIENCES as readonly unknown[]).includes(signInAudience)) {
      throw new Error(`${where}: signInAudience must be one of ${SIGN_IN_AUDIENCES.join(", ")}`);
    }
    if (displayName !== undefined && displayName !== null && typeof displayName !== "string") {
      throw new Error(`${where}: displayName must be a string or null`);
    }
    return {
      clientId,
      clientSecret: clientSecret ?? null,
      redirectUris: redirectUris as string[],
      signInAudience: (signInAudience as SignInAudience | undefined) ?? "AzureADandPersonalMicrosoftAccount",
      displayName: displayName ?? null,
    };
  });
}

/** Entra's redirect URI match: exact, except a loopback `http` URI matches on any port. */
function redirectMatches(registered: string, requested: string): boolean {
  if (registered === requested) return true;
  if (!URL.canParse(registered) || !URL.canParse(requested)) return false;
  const r = new URL(registered);
  const q = new URL(requested);
  return (
    r.protocol === "http:" &&
    q.protocol === "http:" &&
    isLoopbackHost(r.hostname) &&
    r.hostname === q.hostname &&
    r.pathname === q.pathname &&
    r.search === q.search &&
    r.hash === q.hash &&
    q.username === "" &&
    q.password === ""
  );
}

function directoryName(segment: TenantSegment): string {
  if (segment.kind === "tenant") return segment.tenant.displayName ?? segment.tenant.id;
  return segment.kind === "consumers" ? "Microsoft Accounts" : "Microsoft";
}

function appName(app: EntraApplication): string {
  return app.displayName ?? app.clientId;
}

function pairwiseSubject(oid: string, clientId: string): string {
  return new IdGenerator("entra-pairwise").token(`${oid}\u0000${clientId}`, { length: 43, alphabet: ALPHABETS.base64url });
}

async function sha256Base64url(text: string): Promise<string> {
  const digest = new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(text)));
  let binary = "";
  for (const b of digest) binary += String.fromCharCode(b);
  return btoa(binary).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}

function isFormContentType(value: string | null): boolean {
  return value !== null && value.split(";")[0]!.trim().toLowerCase() === "application/x-www-form-urlencoded";
}

function parseBasic(header: string | null): { id: string; secret: string } | null {
  const m = /^basic\s+(\S+)$/i.exec(header?.trim() ?? "");
  if (!m) return null;
  let decoded: string;
  try {
    decoded = atob(m[1]!);
  } catch {
    return null;
  }
  const colon = decoded.indexOf(":");
  if (colon < 0) return null;
  try {
    return { id: decodeURIComponent(decoded.slice(0, colon)), secret: decodeURIComponent(decoded.slice(colon + 1)) };
  } catch {
    return null;
  }
}

export const REFRESH_INVALID_GRANT_QUIRK = "refresh_invalid_grant";
export const REFRESH_INTERACTION_REQUIRED_QUIRK = "refresh_interaction_required";
export const PARTIAL_SCOPE_GRANT_QUIRK = "partial_scope_grant";
/** The id_token carries `email` without `xms_edov`. */
export const UNVERIFIED_EMAIL_QUIRK = "unverified_email_claim";

type ScopeListParams = { scopes: string[] };

/** `{scopes: [non-empty string, ...]}`, at least one. */
function scopeListParams(raw: unknown): ScopeListParams {
  if (!isObject(raw) || Object.keys(raw).some((k) => k !== "scopes")) throw new Error("params are {scopes}");
  const scopes = raw.scopes;
  if (!Array.isArray(scopes) || scopes.length === 0 || !scopes.every((s) => typeof s === "string" && s.trim() !== "")) {
    throw new Error("scopes must be a non-empty list of scope strings");
  }
  return { scopes: [...(scopes as string[])] };
}

function defineQuirks(q: Quirks): void {
  q.define({
    name: REFRESH_INVALID_GRANT_QUIRK,
    description: "a refresh_token grant answers 400 invalid_grant AADSTS50173 (the grant was revoked)",
    cites:
      "Microsoft identity platform, \"Refresh tokens\" (revocation: password change, admin or user revocation) and " +
      "AADSTS error code 50173: the token endpoint answers invalid_grant",
  });
  q.define({
    name: REFRESH_INTERACTION_REQUIRED_QUIRK,
    description: "a refresh_token grant answers 400 interaction_required AADSTS50076 (multi-factor authentication required)",
    cites:
      "Microsoft identity platform, \"Handle errors and exceptions\" (interaction_required) and AADSTS error code 50076: " +
      "a Conditional Access or MFA policy makes a silent refresh fail until the user signs in interactively",
  });
  q.define<ScopeListParams>({
    name: PARTIAL_SCOPE_GRANT_QUIRK,
    description: "the consent screen grants fewer scopes: the user withholds {scopes}, so the code, token, scp and id_token lack them",
    cites:
      "Microsoft identity platform, \"Permissions and consent\": the token response's scope lists what was granted, " +
      "which can be less than what was requested",
    params: scopeListParams,
  });
  q.define({
    name: UNVERIFIED_EMAIL_QUIRK,
    description:
      "an id_token's email claim comes without xms_edov, so nothing attests the address's domain; " +
      "scoped by the signed-in account (spends a use only when the token carries email)",
    cites:
      "Microsoft identity platform, optional claims: email is an unverified, admin-settable attribute, and xms_edov says whether the " +
      "domain owner verified it; Microsoft's 'nOAuth' guidance says not to key identity on an email without it",
  });
}

function setup(ctx: ModuleContext, catalogue: ScopeCatalogue): void {
  const quirkSet = quirks(ctx);
  defineQuirks(quirkSet);
  /** Canonical names of the scopes Entra models among `raw`; another provider's are dropped. */
  const entraScopes = (raw: readonly string[]): string[] =>
    raw.flatMap((s) => {
      try {
        return [catalogue.canonical(s)];
      } catch {
        return [];
      }
    });

  const state = ctx.state<EntraState>("state", {
    init: () => ({ applications: {}, codes: {}, refreshTokens: {}, consents: {} }),
  });

  ctx.subjectGenerator(MICROSOFT_PROVIDER, (ids, { tenant }) => {
    if (tenant === null || tenant.toLowerCase() === CONSUMER_TENANT_ID) {
      // Personal accounts' object ids are zero-prefixed (derived from the PUID).
      const hex = ids.token("microsoft.msa-oid", { length: 16, alphabet: ALPHABETS.hex });
      return `00000000-0000-0000-${hex.slice(0, 4)}-${hex.slice(4)}`;
    }
    return ids.uuid("microsoft.oid");
  });

  ctx.seedSection("entra", (value) => {
    const s = state.get();
    const apps = parseApplications(value, s.applications);
    for (const app of apps) s.applications[app.clientId] = app;
    return { applications: apps.map((a) => a.clientId) };
  });

  const consentKey = (clientId: string, oid: string) => `${clientId} ${oid}`;

  function issueTokens(
    identity: EntraIdentity,
    app: EntraApplication,
    scopes: readonly string[],
    options: { nonce: string | null; refreshScopes: readonly string[] | null },
  ): Response {
    const { account, tid, oid, msa } = identity;
    const iat = Math.floor(ctx.clock.now() / 1000);
    const graphScopes = scopes.filter((s) => !isOidcScope(s));
    const oidcClaims = ["openid", "profile", "email"].filter((s) => scopes.includes(s));
    const accessToken = signFakeJwt(ctx.ids.seed, {
      aud: GRAPH_APP_ID,
      iss: `https://sts.windows.net/${tid}/`,
      iat,
      nbf: iat,
      exp: iat + ACCESS_TOKEN_LIFETIME_S,
      ...(app.displayName === null ? {} : { app_displayname: app.displayName }),
      appid: app.clientId,
      idtyp: "user",
      name: account.displayName,
      oid,
      scp: [...graphScopes, ...oidcClaims].join(" "),
      sub: pairwiseSubject(oid, GRAPH_APP_ID),
      tid,
      ...(msa ? {} : { upn: account.address }),
      unique_name: account.address,
      uti: ctx.ids.token("entra.uti", { length: 22, alphabet: ALPHABETS.base64url }),
      ver: "1.0",
    });
    const body: Record<string, unknown> = {
      token_type: "Bearer",
      scope: (graphScopes.length > 0 ? graphScopes.map(echoForm) : oidcClaims).join(" "),
      expires_in: ACCESS_TOKEN_LIFETIME_S,
      ext_expires_in: ACCESS_TOKEN_LIFETIME_S,
      access_token: accessToken,
    };
    if (options.refreshScopes !== null) {
      const refreshToken = ctx.ids.token("entra.refresh", { length: 160, alphabet: ALPHABETS.base64url, prefix: "1.A" });
      const now = ctx.clock.now();
      state.get().refreshTokens[refreshToken] = {
        clientId: app.clientId,
        oid,
        scopes: [...options.refreshScopes],
        issuedAtMs: now,
        expiresAtMs: now + REFRESH_TOKEN_LIFETIME_MS,
        revoked: false,
      };
      body.refresh_token = refreshToken;
    }
    if (scopes.includes("openid")) {
      const claims: Record<string, unknown> = { aud: app.clientId, iss: `https://login.microsoftonline.com/${tid}/v2.0`, iat, nbf: iat, exp: iat + ID_TOKEN_LIFETIME_S };
      if (scopes.includes("profile")) {
        claims.name = account.displayName;
        claims.preferred_username = account.address;
      }
      const email = scopes.includes("email") ? emailClaim(account) : null;
      if (email !== null) {
        claims.email = email;
        const edov = edovClaim(identity);
        const unverified = quirkSet.check(UNVERIFIED_EMAIL_QUIRK, { account, route: "entra/token" }) !== undefined;
        if (edov !== undefined && !unverified) claims.xms_edov = edov;
      }
      if (options.nonce !== null) claims.nonce = options.nonce;
      Object.assign(claims, { oid, sub: pairwiseSubject(oid, app.clientId), tid, ver: "2.0" });
      body.id_token = signFakeJwt(ctx.ids.seed, claims);
    }
    return json(body, { headers: { "cache-control": "no-store, no-cache", pragma: "no-cache" } });
  }

  async function authorize({ url, params, module, route, caller }: RouteContext): Promise<Response> {
    const q = url.searchParams;
    const segment = resolveSegment(ctx.directory, params.tenant!);
    if (!segment) {
      return errorPage(ctx, 90002, `Tenant '${params.tenant}' not found. Check to make sure you have the correct tenant ID and are signing into the correct cloud.`);
    }
    const clientId = q.get("client_id");
    if (!clientId) return errorPage(ctx, 900144, missingParameter("client_id"));
    const app = own(state.get().applications, clientId);
    if (!app) {
      return errorPage(
        ctx,
        700016,
        `Application with identifier '${clientId}' was not found in the directory '${directoryName(segment)}'. This can happen if the application has not been installed by the administrator of the tenant or consented to by any user in the tenant. You may have sent your authentication request to the wrong tenant.`,
      );
    }
    const requestedRedirect = q.get("redirect_uri");
    if (requestedRedirect !== null && !app.redirectUris.some((r) => redirectMatches(r, requestedRedirect))) {
      return errorPage(
        ctx,
        50011,
        `The redirect URI '${requestedRedirect}' specified in the request does not match the redirect URIs configured for the application '${clientId}'. Make sure the redirect URI sent in the request matches one added to your application in the Azure portal.`,
      );
    }
    const redirectUri = requestedRedirect ?? app.redirectUris[0]!;
    if (app.signInAudience === "PersonalMicrosoftAccount" && segment.kind !== "consumers") {
      return errorPage(ctx, 9002331, `Application '${clientId}'(${appName(app)}) is configured for use by Microsoft Account users only. Please use the /consumers endpoint to serve this request.`);
    }
    if (app.signInAudience === "AzureADMultipleOrgs" && segment.kind === "consumers") {
      return errorPage(ctx, 9002332, `Application '${clientId}'(${appName(app)}) is configured for use by Azure Active Directory users only. Please do not use the /consumers endpoint to serve this request.`);
    }

    // From here on the redirect URI is trusted: protocol errors go back to the app.
    const target: RedirectTarget = { redirectUri, mode: "query", state: q.get("state") };
    const mode = q.get("response_mode");
    if (mode !== null && !(RESPONSE_MODES as readonly string[]).includes(mode)) {
      return redirectError(ctx, target, "invalid_request", 90023, `The provided value '${mode}' for the input parameter 'response_mode' is not valid.`);
    }
    if (mode !== null) target.mode = mode as ResponseMode;
    const responseType = q.get("response_type");
    if (!responseType) return redirectError(ctx, target, "invalid_request", 900144, missingParameter("response_type"));
    const sortedType = responseType.split(/\s+/).filter(Boolean).sort().join(" ");
    if (sortedType !== "code") {
      if (UNMODELLED_RESPONSE_TYPES.has(sortedType)) {
        throw new FakeUnimplementedError({ kind: "query_parameter", parameter: "response_type", what: `response_type ${JSON.stringify(responseType)}: only the authorization code flow (response_type=code) is modelled` });
      }
      return redirectError(ctx, target, "unsupported_response_type", 700054, `response_type '${responseType}' is not enabled for the application.`);
    }
    const scopeRaw = q.get("scope") ?? "";
    if (scopeRaw.trim() === "") return redirectError(ctx, target, "invalid_request", 900144, missingParameter("scope"));
    const requested = catalogue.parse(scopeRaw);

    const challenge = q.get("code_challenge");
    const method = q.get("code_challenge_method");
    let pkce: CodeRecord["pkce"] = null;
    if (challenge === null) {
      if (method !== null) return redirectError(ctx, target, "invalid_request", 900144, missingParameter("code_challenge"));
    } else {
      const m = method ?? "plain";
      if (m !== "S256" && m !== "plain") {
        return redirectError(ctx, target, "invalid_request", 90023, `The provided value '${m}' for the input parameter 'code_challenge_method' is not valid.`);
      }
      if (!/^[A-Za-z0-9._~-]{43,128}$/.test(challenge)) {
        return redirectError(ctx, target, "invalid_request", 501491, "Invalid size of Code_Challenge parameter.");
      }
      pkce = { challenge, method: m };
    }

    const prompt = q.get("prompt");
    if (prompt === "create") {
      throw new FakeUnimplementedError({ kind: "query_parameter", parameter: "prompt", what: "prompt=create (self-service sign-up) isn't modelled" });
    }
    if (prompt !== null && !PROMPTS.includes(prompt)) {
      return redirectError(ctx, target, "invalid_request", 90023, `The provided value '${prompt}' for the input parameter 'prompt' is not valid.`);
    }
    const silent = prompt === "none";
    const loginRequired = () => redirectError(ctx, target, "login_required", 50058, "A silent sign-in request was sent but no user is signed in.");

    const hint = q.get("login_hint");
    let account: Account | undefined;
    if (hint !== null && hint.trim() !== "") {
      account = ctx.directory.findAccount(MICROSOFT_PROVIDER, hint);
      if (!account) {
        if (silent) return loginRequired();
        return errorPage(ctx, 50034, `The user account ${hint} does not exist in the ${directoryName(segment)} directory. To sign into this application, the account must be added to the directory.`);
      }
    } else {
      account = ctx.signIn.take(MICROSOFT_PROVIDER);
      if (!account) {
        if (silent) return loginRequired();
        throw new FakeUnimplementedError({
          what: "interactive sign-in: an authorize request with no login_hint and no next sign-in set (PUT /__fake/next-sign-in)",
        });
      }
    }
    const identity = identityOf(ctx.directory, account);
    const refusal =
      segmentRefusal(segment, identity, clientId) ??
      (app.signInAudience === "AzureADMultipleOrgs" && identity.msa ? personalNotSupported(account.address) : null);
    if (refusal) return errorPage(ctx, refusal.code, refusal.message);

    const policy = consentPolicy(account);
    const s = state.get();
    const key = consentKey(clientId, identity.oid);
    const consented = own(s.consents, key) ?? [];
    const consentScreen = !silent && (prompt === "consent" || requested.some((sc) => !isOidcScope(sc) && !consented.includes(sc)));
    const unticked = consentScreen
      ? quirkSet.check<ScopeListParams>(PARTIAL_SCOPE_GRANT_QUIRK, { account, route: `${module}/${route}`, caller })
      : undefined;
    const withheld = new Set([...policy.withhold.map((sc) => catalogue.canonical(sc)), ...entraScopes(unticked?.scopes ?? [])]);
    const granted = requested.filter((sc) => !withheld.has(sc));
    const fresh = granted.filter((sc) => !isOidcScope(sc) && !consented.includes(sc));
    if (silent && fresh.length > 0) {
      return redirectError(
        ctx,
        target,
        "consent_required",
        65001,
        `The user or administrator has not consented to use the application with ID '${clientId}' named '${appName(app)}'. Send an interactive authorization request for this user and resource.`,
      );
    }
    if (policy.decline && (fresh.length > 0 || prompt === "consent")) {
      return redirectError(ctx, target, "access_denied", 65004, "User declined to consent to access the app.", { error_subcode: "cancel" });
    }
    const allConsented = [...consented, ...fresh];
    s.consents[key] = allConsented;

    const now = ctx.clock.now();
    const code = ctx.ids.token("entra.code", { length: 96, alphabet: ALPHABETS.base64url, prefix: "1.A" });
    s.codes[code] = {
      clientId,
      oid: identity.oid,
      redirectUri,
      scopes: [...granted.filter(isOidcScope), ...allConsented],
      nonce: q.get("nonce"),
      pkce,
      issuedAtMs: now,
      expiresAtMs: now + CODE_LIFETIME_MS,
      redeemed: false,
    };
    return respondToApp(target, { code, session_state: ctx.ids.uuid("entra.session") });
  }

  function authenticateClient(request: Request, form: URLSearchParams): EntraApplication {
    const basic = parseBasic(request.headers.get("authorization"));
    const bodyId = form.get("client_id");
    if (basic && bodyId !== null && bodyId !== basic.id) {
      throw tokenError(ctx, 400, "invalid_request", 90023, "The client_id in the request body doesn't match the one in the Authorization header.");
    }
    const clientId = basic?.id ?? bodyId;
    if (!clientId) throw tokenError(ctx, 400, "invalid_request", 900144, missingParameter("client_id"));
    const app = own(state.get().applications, clientId);
    if (!app) {
      throw tokenError(
        ctx,
        400,
        "unauthorized_client",
        700016,
        `Application with identifier '${clientId}' was not found in the directory. This can happen if the application has not been installed by the administrator of the tenant or consented to by any user in the tenant.`,
      );
    }
    const secret = basic?.secret ?? form.get("client_secret");
    if (app.clientSecret === null) {
      if (secret !== null) {
        throw tokenError(ctx, 401, "invalid_client", 700025, "Client is public so neither 'client_assertion' nor 'client_secret' should be presented.");
      }
    } else if (secret === null) {
      throw tokenError(ctx, 401, "invalid_client", 7000218, "The request body must contain the following parameter: 'client_assertion' or 'client_secret'.");
    } else if (secret !== app.clientSecret) {
      throw tokenError(
        ctx,
        401,
        "invalid_client",
        7000215,
        `Invalid client secret provided. Ensure the secret being sent in the request is the client secret value, not the client secret ID, for a secret added to app '${clientId}'.`,
      );
    }
    return app;
  }

  /** The account a grant was issued to, admitted by this endpoint's tenant segment. */
  function grantIdentity(segment: TenantSegment, oid: string, clientId: string): EntraIdentity {
    const account = ctx.directory.findBySubject(MICROSOFT_PROVIDER, oid);
    if (!account) {
      throw tokenError(ctx, 400, "invalid_grant", 50034, `The user account ${oid} does not exist in the ${directoryName(segment)} directory.`);
    }
    const identity = identityOf(ctx.directory, account);
    const refusal = segmentRefusal(segment, identity, clientId);
    if (refusal) throw tokenError(ctx, 400, "invalid_grant", refusal.code, refusal.message);
    return identity;
  }

  /** The `scope` parameter narrowed to the grant, or the whole grant when absent. */
  function narrowScopes(form: URLSearchParams, app: EntraApplication, grant: readonly string[]): string[] {
    const raw = form.get("scope");
    if (raw === null || raw.trim() === "") return [...grant];
    const asked = catalogue.parse(raw);
    const beyond = asked.filter((s) => !grant.includes(s));
    if (beyond.length > 0) {
      throw tokenError(
        ctx,
        400,
        "invalid_grant",
        65001,
        `The user or administrator has not consented to use the application with ID '${app.clientId}' named '${appName(app)}'. Send an interactive authorization request for this user and resource.`,
        { suberror: "consent_required" },
      );
    }
    return asked;
  }

  async function tokenEndpoint({ request, params, module, route, caller }: RouteContext): Promise<Response> {
    const segment = resolveSegment(ctx.directory, params.tenant!);
    if (!segment) throw tokenError(ctx, 400, "invalid_request", 90002, `Tenant '${params.tenant}' not found. Check to make sure you have the correct tenant ID and are signing into the correct cloud.`);
    if (!isFormContentType(request.headers.get("content-type"))) {
      throw tokenError(ctx, 400, "invalid_request", 900144, missingParameter("grant_type"));
    }
    const form = new URLSearchParams(await request.text());
    const grantType = form.get("grant_type");
    if (!grantType) throw tokenError(ctx, 400, "invalid_request", 900144, missingParameter("grant_type"));
    if (UNMODELLED_GRANTS.has(grantType)) {
      throw new FakeUnimplementedError({ kind: "body_field", field: "grant_type", what: `grant_type ${grantType}: only authorization_code and refresh_token are modelled` });
    }
    if (grantType !== "authorization_code" && grantType !== "refresh_token") {
      throw tokenError(ctx, 400, "unsupported_grant_type", 70003, `The app requested an unsupported grant type '${grantType}'.`);
    }
    const known: readonly string[] = TOKEN_FIELDS[grantType];
    for (const field of new Set(form.keys())) {
      if (!known.includes(field)) {
        throw new FakeUnimplementedError({
          kind: "body_field",
          field,
          what: `body field ${JSON.stringify(field)} on POST ${ENTRA_LOGIN_HOST}/{tenant}/oauth2/v2.0/token (grant_type=${grantType})`,
        });
      }
    }
    // The only await of a redemption happens before any state is read, so the
    // check-and-mark below is atomic: two concurrent redemptions of one code
    // can't both pass.
    const verifier = form.get("code_verifier");
    const verifierS256 = verifier === null ? null : await sha256Base64url(verifier);
    const app = authenticateClient(request, form);
    const s = state.get();
    const now = ctx.clock.now();
    const malformed = () => tokenError(ctx, 400, "invalid_grant", 9002313, "Invalid request. Request is malformed or invalid.");
    const wrongClient = () => tokenError(ctx, 400, "invalid_grant", 70000, "Provided grant is invalid or malformed.");

    if (grantType === "authorization_code") {
      const code = form.get("code");
      if (!code) throw tokenError(ctx, 400, "invalid_request", 900144, missingParameter("code"));
      const rec = own(s.codes, code);
      if (!rec) throw malformed();
      if (rec.clientId !== app.clientId) throw wrongClient();
      if (rec.redeemed) {
        throw tokenError(ctx, 400, "invalid_grant", 54005, "OAuth2 Authorization code was already redeemed, please retry with a new valid code or use an existing refresh token.");
      }
      if (rec.revoked) {
        throw tokenError(
          ctx,
          400,
          "invalid_grant",
          50173,
          `The provided grant has expired due to it being revoked, a fresh auth token is needed. The grant was issued on '${new Date(rec.issuedAtMs).toISOString()}'.`,
        );
      }
      if (now >= rec.expiresAtMs) {
        throw tokenError(ctx, 400, "invalid_grant", 70008, "The provided authorization code or refresh token has expired due to inactivity. Send a new interactive authorization request for this user and resource.");
      }
      const redirectUri = form.get("redirect_uri");
      if (redirectUri === null) throw tokenError(ctx, 400, "invalid_request", 900144, missingParameter("redirect_uri"));
      if (redirectUri !== rec.redirectUri) {
        throw tokenError(ctx, 400, "invalid_grant", 500112, `The reply address '${redirectUri}' does not match the reply address '${rec.redirectUri}' provided when requesting Authorization code.`);
      }
      if (rec.pkce) {
        const matches = (rec.pkce.method === "plain" ? verifier : verifierS256) === rec.pkce.challenge;
        if (!matches) {
          throw tokenError(ctx, 400, "invalid_grant", 501481, "The Code_Verifier does not match the code_challenge supplied in the authorization request.");
        }
      }
      const identity = grantIdentity(segment, rec.oid, app.clientId);
      const scopes = narrowScopes(form, app, rec.scopes);
      rec.redeemed = true;
      return issueTokens(identity, app, scopes, { nonce: rec.nonce, refreshScopes: scopes.includes("offline_access") ? rec.scopes : null });
    }

    const refreshToken = form.get("refresh_token");
    if (!refreshToken) throw tokenError(ctx, 400, "invalid_request", 900144, missingParameter("refresh_token"));
    const rec = own(s.refreshTokens, refreshToken);
    if (!rec) throw malformed();
    if (rec.clientId !== app.clientId) throw wrongClient();
    if (rec.revoked) {
      throw tokenError(
        ctx,
        400,
        "invalid_grant",
        50173,
        `The provided grant has expired due to it being revoked, a fresh auth token is needed. The grant was issued on '${new Date(rec.issuedAtMs).toISOString()}'.`,
      );
    }
    if (now >= rec.expiresAtMs) {
      throw tokenError(
        ctx,
        400,
        "invalid_grant",
        700082,
        `The refresh token has expired due to inactivity. The token was issued on ${new Date(rec.issuedAtMs).toISOString()} and was inactive for 90.00:00:00.`,
      );
    }
    const identity = grantIdentity(segment, rec.oid, app.clientId);
    const match = { account: identity.account, route: `${module}/${route}`, caller };
    if (quirkSet.check(REFRESH_INVALID_GRANT_QUIRK, match) !== undefined) {
      throw tokenError(
        ctx,
        400,
        "invalid_grant",
        50173,
        `The provided grant has expired due to it being revoked, a fresh auth token is needed. The grant was issued on '${new Date(rec.issuedAtMs).toISOString()}'.`,
      );
    }
    if (quirkSet.check(REFRESH_INTERACTION_REQUIRED_QUIRK, match) !== undefined) {
      throw tokenError(
        ctx,
        400,
        "interaction_required",
        50076,
        `Due to a configuration change made by your administrator, or because you moved to a new location, you must use multi-factor authentication to access '${GRAPH_APP_ID}'.`,
      );
    }
    // The grant follows consent given since (incremental consent).
    const consented = own(s.consents, consentKey(app.clientId, rec.oid)) ?? [];
    const grant = [...rec.scopes, ...consented.filter((sc) => !rec.scopes.includes(sc))];
    const scopes = narrowScopes(form, app, grant);
    return issueTokens(identity, app, scopes, { nonce: null, refreshScopes: grant });
  }

  // Consents are keyed `<clientId> <oid>`, which the generic account purge can't match.
  ctx.onAccountDelete((account) => {
    if (account.provider !== MICROSOFT_PROVIDER) return;
    const s = state.get();
    for (const key of Object.keys(s.consents)) if (key.endsWith(` ${account.subject}`)) delete s.consents[key];
  });

  ctx.control({
    method: "POST",
    path: "/__fake/entra/revoke",
    handler: async ({ json: body }) => {
      const b = await body();
      const bad = (error: string, message: string) => new FakeHttpError(400, { error, message });
      if (!isObject(b) || typeof b.address !== "string" || Object.keys(b).some((k) => k !== "address" && k !== "clientId")) {
        throw bad("invalid_revoke", "body must be {address: string, clientId?: string}");
      }
      if (b.clientId !== undefined && typeof b.clientId !== "string") throw bad("invalid_revoke", "clientId must be a string");
      const account = ctx.directory.findAccount(MICROSOFT_PROVIDER, b.address);
      if (!account) throw bad("unknown_account", `no microsoft account answers to ${b.address}`);
      const s = state.get();
      const clientId = b.clientId as string | undefined;
      if (clientId !== undefined && !Object.hasOwn(s.applications, clientId)) throw bad("unknown_client", `no application ${clientId}`);
      const oid = account.subject;
      let revoked = 0;
      for (const rec of Object.values(s.refreshTokens)) {
        if (rec.oid === oid && (clientId === undefined || rec.clientId === clientId) && !rec.revoked) {
          rec.revoked = true;
          revoked++;
        }
      }
      // A code issued before the revoke is part of the revoked grant too.
      for (const rec of Object.values(s.codes)) {
        if (rec.oid === oid && (clientId === undefined || rec.clientId === clientId) && !rec.redeemed) rec.revoked = true;
      }
      for (const key of Object.keys(s.consents)) {
        if (key.endsWith(` ${oid}`) && (clientId === undefined || key === consentKey(clientId, oid))) delete s.consents[key];
      }
      return json({ revoked });
    },
  });

  ctx.route({
    name: "authorize",
    method: "GET",
    host: ENTRA_LOGIN_HOST,
    path: `${TENANT_PATH}/authorize`,
    query: AUTHORIZE_QUERY,
    handler: authorize,
  });
  ctx.route({ name: "token", method: "POST", host: ENTRA_LOGIN_HOST, path: `${TENANT_PATH}/token`, handler: tokenEndpoint });
}

export function createEntraModule(options: EntraOptions = {}): FakeModule {
  return defineModule({ name: "entra", setup: (ctx) => setup(ctx, new ScopeCatalogue(options.graphPermissions ?? [])) });
}

/** The Entra module with the default Graph permission list. */
export const entra: FakeModule = createEntraModule();
