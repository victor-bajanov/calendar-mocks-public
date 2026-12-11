/**
 * The Google OAuth 2.0 fake: the consent endpoint (auto-approving), the
 * token endpoint (authorization code with PKCE, refresh), revoke, and both
 * userinfo endpoints, modelled on Google's documented wire format.
 *
 * Sign-in is headless. Authorize signs in as the account `login_hint` names
 * (address or subject id) or, without one, the control plane's next
 * sign-in; it consents as that account's policy says (all scopes, a partial
 * grant, or Cancel) and redirects straight to `redirect_uri`.
 *
 * Seed section `googleOAuth`: `{clients: [...], accounts: [...]}`. Accounts
 * are ordinary directory accounts of provider "google" (the core `accounts`
 * section works too); their consent policy and profile live in attributes.
 *
 * Control: `POST /__fake/google/oauth/grants` (mint tokens without the
 * redirect dance), `PUT /__fake/google/oauth/consent` (an account's consent
 * policy), `POST /__fake/google/oauth/revoke-grants`,
 * `POST /__fake/google/oauth/expire-access-tokens`.
 *
 * Quirks (scoped by the grant's account; route `google.oauth/token` or
 * `google.oauth/authorize`):
 * - `refresh_invalid_grant`: a refresh answers `invalid_grant` "Token has
 *   been expired or revoked." (a grant the user or an admin revoked, or a
 *   testing-mode app's seven-day refresh token). The grant itself is
 *   untouched; revoke it through the control plane for that.
 * - `refresh_interaction_required`: a refresh answers Google's reauth error
 *   (`invalid_grant`, `error_subtype: invalid_rapt`), as under a Workspace
 *   session-length or reauthentication policy.
 * - `partial_scope_grant {scopes}`: when the consent page is shown, the user
 *   unticks `scopes` (granular consent), so the code, token response,
 *   id_token and userinfo carry only what is left. Scopes Google doesn't
 *   model (another provider's) are ignored.
 */

import { ALPHABETS } from "../../core/ids.ts";
import { quirks, type Quirks } from "../../shared/quirks.ts";
import { assertKnownFields, FakeHttpError, FakeUnimplementedError, json } from "../../core/errors.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import type { Account, Json, StateHandle } from "../../core/store.ts";
import { bearerToken, registerTokenLookup } from "./bearer.ts";
import { prepareIdToken } from "./id-token.ts";
import { OPENID, parseScopes, unionScopes, USERINFO_EMAIL, USERINFO_PROFILE } from "./scopes.ts";
import {
  ACCESS_TOKEN_TTL_S,
  accountPolicy,
  checkDeniedScopes,
  CODE_TTL_MS,
  consent,
  emptyState,
  findGrant,
  hostedDomain,
  issueTokens,
  liveAccessToken,
  PROVIDER,
  revokeGrant,
  type Client,
  type Grant,
  type Issued,
  type OAuthState,
} from "./state.ts";
import { base64url, errorPage, insufficientScope, invalidCredentials, loginRequired, oauthError, sha256, tokenJson } from "./wire.ts";

export const HOSTS = {
  accounts: "accounts.google.com",
  oauth2: "oauth2.googleapis.com",
  apis: "www.googleapis.com",
  openidconnect: "openidconnect.googleapis.com",
} as const;

const TOKEN_WHERE = `POST ${HOSTS.oauth2}/token`;
const PKCE_FORMAT = /^[A-Za-z0-9\-._~]{43,128}$/;
const LOOPBACK_HOSTS = new Set(["127.0.0.1", "[::1]", "localhost"]);
/** Grant types Google supports that the fake doesn't model (a 501, not unsupported_grant_type). */
const UNMODELLED_GRANT_TYPES = new Set([
  "urn:ietf:params:oauth:grant-type:jwt-bearer",
  "urn:ietf:params:oauth:grant-type:device_code",
  "urn:ietf:params:oauth:grant-type:token-exchange",
]);

function own<T>(record: Record<string, T>, key: string): T | undefined {
  return Object.hasOwn(record, key) ? record[key] : undefined;
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function badControl(error: string, message: string): FakeHttpError {
  return new FakeHttpError(400, { error, message });
}

function redirectAllowed(client: Client, uri: string): boolean {
  if (client.redirectUris.includes(uri)) return true;
  if (client.type !== "installed") return false;
  let u: URL;
  try {
    u = new URL(uri);
  } catch {
    return false;
  }
  return u.protocol === "http:" && LOOPBACK_HOSTS.has(u.hostname) && u.hash === "" && u.username === "" && u.password === "";
}

/** `uri` with `params` appended to its query, encoded as Google encodes them (%20, not +). */
function withQuery(uri: string, params: [string, string][]): string {
  const extra = params.map(([k, v]) => `${encodeURIComponent(k)}=${encodeURIComponent(v)}`).join("&");
  return `${uri}${uri.includes("?") ? "&" : "?"}${extra}`;
}

function redirect(uri: string, params: [string, string][]): Response {
  return new Response(null, {
    status: 302,
    headers: { location: withQuery(uri, params), "cache-control": "no-cache, no-store, max-age=0, must-revalidate" },
  });
}

export const googleOAuth = defineModule({
  name: "google.oauth",
  setup(ctx) {
    const slot = ctx.state<OAuthState>("state", { init: emptyState });
    const { directory } = ctx;

    ctx.subjectGenerator(PROVIDER, (ids) => ids.token("google.subject", { length: 20, alphabet: ALPHABETS.digits, prefix: "1" }));

    const accountOf = (grant: Grant): Account | undefined => directory.findBySubject(PROVIDER, grant.subject);

    registerTokenLookup(ctx.store, (token) => {
      const live = liveAccessToken(slot.get(), token, ctx.clock.now());
      const account = live && accountOf(live.grant);
      return live && account ? { account, scopes: [...live.record.scopes], clientId: live.grant.clientId } : undefined;
    });

    /** The token response body; awaits the id_token hash after state is already updated. */
    const tokenResponse = async (grant: Grant, issued: Issued, nonce: string | null): Promise<Response> => {
      const account = accountOf(grant)!;
      const mint = prepareIdToken({
        state: slot.get(),
        ids: ctx.ids,
        nowMs: ctx.clock.now(),
        clientId: grant.clientId,
        account,
        policy: accountPolicy(account),
        hd: hostedDomain(directory, account),
        scopes: issued.scopes,
        accessToken: issued.accessToken,
        nonce,
      });
      const body: Record<string, unknown> = { access_token: issued.accessToken, expires_in: ACCESS_TOKEN_TTL_S };
      if (issued.refreshToken !== null) body.refresh_token = issued.refreshToken;
      body.scope = issued.scopes.join(" ");
      body.token_type = "Bearer";
      if (mint) body.id_token = await mint();
      return tokenJson(body);
    };

    const q = quirks(ctx);
    defineQuirks(q);

    registerAuthorize(ctx, slot, q);
    registerToken(ctx, slot, tokenResponse, q);
    registerRevoke(ctx, slot);
    registerUserinfo(ctx, slot);
    registerSeed(ctx, slot);
    registerControl(ctx, slot, tokenResponse);
  },
});

type Slot = StateHandle<OAuthState>;

export const REFRESH_INVALID_GRANT_QUIRK = "refresh_invalid_grant";
export const REFRESH_INTERACTION_REQUIRED_QUIRK = "refresh_interaction_required";
export const PARTIAL_SCOPE_GRANT_QUIRK = "partial_scope_grant";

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
    description: "a refresh_token grant answers 400 invalid_grant \"Token has been expired or revoked.\"",
    cites:
      "Google Identity, Using OAuth 2.0 to Access Google APIs, \"Refresh token expiration\" (revoked access, " +
      "password change, testing-mode seven-day expiry): the token endpoint answers invalid_grant",
  });
  q.define({
    name: REFRESH_INTERACTION_REQUIRED_QUIRK,
    description: "a refresh_token grant answers 400 invalid_grant with error_subtype invalid_rapt (reauthentication required)",
    cites:
      "Google Workspace Admin Help 9368756, \"Set session length for Google Cloud services\": once the session ends, a refresh " +
      "answers invalid_grant \"reauth related error (invalid_rapt)\" until the user signs in again",
  });
  q.define<ScopeListParams>({
    name: PARTIAL_SCOPE_GRANT_QUIRK,
    description: "the consent page grants fewer scopes: the user unticks {scopes}, so the code, token, id_token and userinfo lack them",
    cites:
      "Google Identity, \"How to handle granular permissions\": users can grant only some of the requested scopes, and " +
      "the token response's scope lists only those granted",
    params: scopeListParams,
  });
}

/** The scopes among `raw` that Google models, normalised; another provider's are dropped. */
function googleScopes(raw: readonly string[]): string[] {
  return raw.flatMap((s) => {
    const parsed = parseScopes(s);
    return parsed.kind === "ok" ? parsed.scopes : [];
  });
}
type TokenResponder = (grant: Grant, issued: Issued, nonce: string | null) => Promise<Response>;

function registerAuthorize(ctx: ModuleContext, slot: Slot, quirkSet: Quirks): void {
  ctx.route({
    name: "authorize",
    method: "GET",
    host: HOSTS.accounts,
    path: "/o/oauth2/v2/auth",
    query: [
      "client_id",
      "redirect_uri",
      "response_type",
      "scope",
      "state",
      "access_type",
      "prompt",
      "include_granted_scopes",
      "login_hint",
      "nonce",
      "code_challenge",
      "code_challenge_method",
    ],
    handler: ({ url, module, route, caller }) => {
      const q = url.searchParams;
      const state = slot.get();
      const invalid = (description: string) => errorPage(400, "invalid_request", description);

      // Until the client and redirect are trusted, errors are a page, never a redirect.
      const clientId = q.get("client_id");
      if (clientId === null) return invalid("Missing required parameter: client_id");
      const client = own(state.clients, clientId);
      if (!client) return errorPage(401, "invalid_client", "The OAuth client was not found.");
      const redirectUri = q.get("redirect_uri");
      if (redirectUri === null) return invalid("Missing required parameter: redirect_uri");
      if (!redirectAllowed(client, redirectUri)) {
        return errorPage(400, "redirect_uri_mismatch", `You can't sign in because this app sent an invalid request. redirect_uri=${redirectUri}`);
      }

      const responseType = q.get("response_type");
      if (responseType === null) return invalid("Required parameter is missing: response_type");
      const types = responseType.split(" ").filter((t) => t !== "");
      if (types.length !== 1 || types[0] !== "code") {
        if (types.length > 0 && types.every((t) => ["code", "token", "id_token"].includes(t))) {
          throw new FakeUnimplementedError({ kind: "behaviour", what: `response_type=${responseType} on GET ${HOSTS.accounts}/o/oauth2/v2/auth` });
        }
        return errorPage(400, "unsupported_response_type", `Invalid response_type: ${responseType}`);
      }

      const rawScope = q.get("scope");
      if (rawScope === null || rawScope.trim() === "") return invalid("Missing required parameter: scope");
      const parsed = parseScopes(rawScope);
      if (parsed.kind === "unmodelled") {
        throw new FakeUnimplementedError({ kind: "behaviour", what: `scope ${parsed.scope} on GET ${HOSTS.accounts}/o/oauth2/v2/auth` });
      }
      if (parsed.kind === "invalid") {
        return errorPage(400, "invalid_scope", `Some requested scopes were invalid. {invalid=[${parsed.invalid.join(", ")}]}`);
      }
      const requested = parsed.scopes;

      const accessType = q.get("access_type") ?? "online";
      if (accessType !== "online" && accessType !== "offline") return invalid(`Invalid access_type: ${accessType}`);
      const prompt = (q.get("prompt") ?? "").split(" ").filter((p) => p !== "");
      if (prompt.some((p) => !["none", "consent", "select_account"].includes(p)) || (prompt.includes("none") && prompt.length > 1)) {
        return invalid(`Invalid prompt: ${q.get("prompt")}`);
      }
      const includeGranted = q.get("include_granted_scopes") ?? "false";
      if (includeGranted !== "true" && includeGranted !== "false") return invalid(`Invalid include_granted_scopes: ${includeGranted}`);

      const challenge = q.get("code_challenge");
      const method = q.get("code_challenge_method");
      if (method !== null && challenge === null) return invalid("Missing required parameter: code_challenge");
      if (method !== null && method !== "S256" && method !== "plain") return invalid(`Invalid code_challenge_method: ${method}`);
      if (challenge !== null && !PKCE_FORMAT.test(challenge)) return invalid("Invalid code_challenge");

      const st = q.get("state");
      const back = (params: [string, string][]) => redirect(redirectUri, st === null ? params : [["state", st], ...params]);

      // Who signs in: login_hint (address or subject id), else the next sign-in.
      const hint = q.get("login_hint");
      let account: Account | undefined;
      if (hint !== null) {
        account = ctx.directory.findAccount(PROVIDER, hint) ?? ctx.directory.findBySubject(PROVIDER, hint);
        if (!account) throw new FakeHttpError(400, { error: "fake_unknown_account", message: `no Google account answers to login_hint ${hint}` });
      } else {
        account = ctx.signIn.take(PROVIDER);
      }
      const silent = prompt.includes("none");
      if (!account) {
        if (silent) return back([["error", "login_required"]]);
        throw new FakeHttpError(400, {
          error: "fake_no_sign_in",
          message: "nobody to sign in as: pass login_hint or set PUT /__fake/next-sign-in",
        });
      }

      const existing = findGrant(state, client.clientId, account.subject);
      const covered = existing !== undefined && requested.every((s) => existing.scopes.includes(s));
      let granted: string[];
      let consentShown: boolean;
      if (silent) {
        if (!covered) return back([["error", "consent_required"]]);
        granted = requested;
        consentShown = false;
      } else {
        consentShown = prompt.includes("consent") || !covered;
        const policy = accountPolicy(account);
        if (consentShown && policy.denyConsent) return back([["error", "access_denied"]]);
        const unticked = consentShown
          ? quirkSet.check<ScopeListParams>(PARTIAL_SCOPE_GRANT_QUIRK, { account, route: `${module}/${route}`, caller })
          : undefined;
        const withheld = [...policy.deniedScopes, ...googleScopes(unticked?.scopes ?? [])];
        granted = consentShown ? requested.filter((s) => !withheld.includes(s)) : requested;
      }
      const tokenScopes = includeGranted === "true" && existing ? unionScopes(existing.scopes, granted) : granted;
      consent(state, ctx.ids, client.clientId, account.subject, granted);

      const code = ctx.ids.token("google.oauth.code", { length: 72, alphabet: ALPHABETS.base64url, prefix: "4/0" });
      state.codes[code] = {
        clientId: client.clientId,
        subject: account.subject,
        redirectUri,
        scopes: tokenScopes,
        codeChallenge: challenge,
        codeChallengeMethod: challenge === null ? null : method === "S256" ? "S256" : "plain",
        nonce: q.get("nonce"),
        refresh: accessType === "offline" && (prompt.includes("consent") || existing === undefined),
        expiresAtMs: ctx.clock.now() + CODE_TTL_MS,
      };
      const params: [string, string][] = [
        ["code", code],
        ["scope", tokenScopes.join(" ")],
        ["authuser", "0"],
      ];
      const hd = hostedDomain(ctx.directory, account);
      if (hd !== null) params.push(["hd", hd]);
      params.push(["prompt", consentShown ? "consent" : "none"]);
      return back(params);
    },
  });
}

/** Client authentication at the token endpoint: HTTP Basic, else body fields. */
function authenticateClient(state: OAuthState, request: Request, fields: Record<string, string>): Client {
  let clientId = fields.client_id;
  let secret = fields.client_secret;
  const basic = /^Basic\s+(\S+)$/i.exec(request.headers.get("authorization") ?? "");
  if (basic) {
    let decoded: string;
    try {
      decoded = atob(basic[1]!);
    } catch {
      throw oauthError(401, "invalid_client", "Unauthorized");
    }
    const i = decoded.indexOf(":");
    if (i < 0) throw oauthError(401, "invalid_client", "Unauthorized");
    clientId = decodeURIComponent(decoded.slice(0, i));
    secret = decodeURIComponent(decoded.slice(i + 1));
  }
  if (clientId === undefined) throw oauthError(400, "invalid_request", "Could not determine client ID from request.");
  const client = own(state.clients, clientId);
  if (!client) throw oauthError(401, "invalid_client", "The OAuth client was not found.");
  if (secret === undefined) throw oauthError(400, "invalid_request", "client_secret is missing.");
  if (secret !== client.clientSecret) throw oauthError(401, "invalid_client", "Unauthorized");
  return client;
}

function isFormBody(request: Request): boolean {
  const ct = request.headers.get("content-type");
  return ct !== null && ct.split(";")[0]!.trim().toLowerCase() === "application/x-www-form-urlencoded";
}

async function formFields(request: Request, where: string): Promise<Record<string, string>> {
  if (request.body !== null && !isFormBody(request)) {
    throw new FakeUnimplementedError({ kind: "behaviour", what: `content-type ${request.headers.get("content-type")} on ${where}` });
  }
  return Object.fromEntries(new URLSearchParams(await request.text()));
}

function registerToken(ctx: ModuleContext, slot: Slot, respond: TokenResponder, q: Quirks): void {
  ctx.route({
    name: "token",
    method: "POST",
    host: HOSTS.oauth2,
    path: "/token",
    handler: async ({ request, module, route, caller }) => {
      const fields = await formFields(request, TOKEN_WHERE);
      const grantType = fields.grant_type ?? "";
      if (UNMODELLED_GRANT_TYPES.has(grantType)) {
        throw new FakeUnimplementedError({ kind: "behaviour", what: `grant_type=${grantType} on ${TOKEN_WHERE}` });
      }
      if (grantType === "authorization_code") {
        assertKnownFields(fields, ["grant_type", "code", "redirect_uri", "client_id", "client_secret", "code_verifier"], TOKEN_WHERE);
        // Every await happens before the checks, so a code is checked and
        // consumed in one synchronous step even under concurrent exchanges.
        const verifier = fields.code_verifier;
        const verifierHash = verifier === undefined ? null : base64url(await sha256(verifier));
        return exchangeCode(ctx, slot.get(), request, fields, verifierHash, respond);
      }
      if (grantType === "refresh_token") {
        assertKnownFields(fields, ["grant_type", "refresh_token", "client_id", "client_secret"], TOKEN_WHERE);
        return refresh(ctx, slot.get(), request, fields, respond, (account) => {
          const match = { account, route: `${module}/${route}`, caller };
          if (q.check(REFRESH_INVALID_GRANT_QUIRK, match) !== undefined) {
            throw oauthError(400, "invalid_grant", "Token has been expired or revoked.");
          }
          if (q.check(REFRESH_INTERACTION_REQUIRED_QUIRK, match) !== undefined) throw reauthRequired();
        });
      }
      throw oauthError(400, "unsupported_grant_type", `Invalid grant_type: ${grantType}`);
    },
  });
}

function exchangeCode(
  ctx: ModuleContext,
  state: OAuthState,
  request: Request,
  fields: Record<string, string>,
  verifierHash: string | null,
  respond: TokenResponder,
): Promise<Response> {
  const client = authenticateClient(state, request, fields);
  const code = fields.code;
  if (code === undefined) throw oauthError(400, "invalid_request", "Missing required parameter: code");
  if (!code.startsWith("4/")) throw oauthError(400, "invalid_grant", "Malformed auth code.");
  const redirectUri = fields.redirect_uri;
  if (redirectUri === undefined) throw oauthError(400, "invalid_request", "Missing parameter: redirect_uri");
  const record = own(state.codes, code);
  if (!record) throw oauthError(400, "invalid_grant", "Bad Request");
  if (ctx.clock.now() >= record.expiresAtMs) {
    delete state.codes[code];
    throw oauthError(400, "invalid_grant", "Bad Request");
  }
  if (record.clientId !== client.clientId) throw oauthError(400, "invalid_grant", "Bad Request");
  if (record.redirectUri !== redirectUri) throw oauthError(400, "redirect_uri_mismatch", "Bad Request");
  const verifier = fields.code_verifier;
  if (record.codeChallenge === null) {
    if (verifier !== undefined) throw oauthError(400, "invalid_request", "code_verifier or verifier is not needed.");
  } else {
    if (verifier === undefined) throw oauthError(400, "invalid_grant", "Missing code verifier.");
    const presented = record.codeChallengeMethod === "S256" ? verifierHash : verifier;
    if (!PKCE_FORMAT.test(verifier) || presented !== record.codeChallenge) throw oauthError(400, "invalid_grant", "Invalid code verifier.");
  }
  delete state.codes[code];
  const grant = findGrant(state, record.clientId, record.subject);
  if (!grant || !ctx.directory.findBySubject(PROVIDER, record.subject)) throw oauthError(400, "invalid_grant", "Bad Request");
  const issued = issueTokens(state, ctx.ids, ctx.clock.now(), grant, record.scopes, record.refresh);
  return respond(grant, issued, record.nonce);
}

/** Google's answer to a refresh once a reauthentication policy has ended the session. */
function reauthRequired(): FakeHttpError {
  return oauthError(400, "invalid_grant", "reauth related error (invalid_rapt)", {
    error_uri: "https://support.google.com/a/answer/9368756",
    error_subtype: "invalid_rapt",
  });
}

function refresh(
  ctx: ModuleContext,
  state: OAuthState,
  request: Request,
  fields: Record<string, string>,
  respond: TokenResponder,
  quirkCheck: (account: Account) => void,
): Promise<Response> {
  const client = authenticateClient(state, request, fields);
  const token = fields.refresh_token;
  if (token === undefined) throw oauthError(400, "invalid_request", "Missing required parameter: refresh_token");
  const record = own(state.refreshTokens, token);
  const grant = record && own(state.grants, record.grantId);
  if (!record || !grant || !ctx.directory.findBySubject(PROVIDER, grant.subject)) {
    throw oauthError(400, "invalid_grant", "Token has been expired or revoked.");
  }
  if (grant.clientId !== client.clientId) throw oauthError(400, "unauthorized_client", "Unauthorized");
  quirkCheck(ctx.directory.findBySubject(PROVIDER, grant.subject)!);
  const issued = issueTokens(state, ctx.ids, ctx.clock.now(), grant, record.scopes, false);
  return respond(grant, issued, null);
}

function registerRevoke(ctx: ModuleContext, slot: Slot): void {
  const where = `POST ${HOSTS.oauth2}/revoke`;
  ctx.route({
    name: "revoke",
    method: "POST",
    host: HOSTS.oauth2,
    path: "/revoke",
    query: ["token"],
    handler: async ({ request, url }) => {
      const fields = await formFields(request, where);
      assertKnownFields(fields, ["token"], where);
      const token = fields.token ?? url.searchParams.get("token");
      if (token === null || token === "") throw oauthError(400, "invalid_request", "Bad Request");
      const state = slot.get();
      // Either kind of token revokes the whole grant. An expired access
      // token is no longer a handle on it.
      const grantId =
        own(state.refreshTokens, token)?.grantId ?? liveAccessToken(state, token, ctx.clock.now())?.grant.id;
      if (grantId === undefined || !own(state.grants, grantId)) throw oauthError(400, "invalid_token", "Token expired or revoked");
      revokeGrant(state, grantId);
      return json({});
    },
  });
}

function registerUserinfo(ctx: ModuleContext, slot: Slot): void {
  const identity = (request: Request) => {
    const token = bearerToken(request);
    const live = token === null ? undefined : liveAccessToken(slot.get(), token, ctx.clock.now());
    const account = live && ctx.directory.findBySubject(PROVIDER, live.grant.subject);
    if (!live || !account) return undefined;
    const scopes = live.record.scopes;
    return {
      account,
      policy: accountPolicy(account),
      hd: hostedDomain(ctx.directory, account),
      email: scopes.includes(USERINFO_EMAIL),
      profile: scopes.includes(USERINFO_PROFILE),
      any: scopes.some((s) => s === OPENID || s === USERINFO_EMAIL || s === USERINFO_PROFILE),
    };
  };
  const profile = (who: NonNullable<ReturnType<typeof identity>>, out: Record<string, unknown>) => {
    out.name = who.account.displayName;
    if (who.policy.givenName !== null) out.given_name = who.policy.givenName;
    if (who.policy.familyName !== null) out.family_name = who.policy.familyName;
    if (who.policy.picture !== null) out.picture = who.policy.picture;
    if (who.policy.locale !== null) out.locale = who.policy.locale;
  };

  ctx.route({
    name: "userinfo.v2",
    method: "GET",
    host: HOSTS.apis,
    path: "/oauth2/v2/userinfo",
    handler: ({ request }: RouteContext) => {
      if (request.headers.get("authorization") === null) throw loginRequired();
      const who = identity(request);
      if (!who) throw invalidCredentials();
      if (!who.any) throw insufficientScope([OPENID, USERINFO_EMAIL, USERINFO_PROFILE]);
      const out: Record<string, unknown> = { id: who.account.subject };
      if (who.email) {
        out.email = who.account.address;
        out.verified_email = who.policy.verifiedEmail;
      }
      if (who.profile) profile(who, out);
      if (who.hd !== null) out.hd = who.hd;
      return json(out);
    },
  });

  ctx.route({
    name: "userinfo.oidc",
    method: "GET",
    host: HOSTS.openidconnect,
    path: "/v1/userinfo",
    handler: ({ request }: RouteContext) => {
      const who = identity(request);
      if (!who) throw new FakeHttpError(401, { error: "invalid_request", error_description: "Invalid Credentials" });
      if (!who.any) throw new FakeHttpError(403, { error: "insufficient_scope", error_description: "Insufficient Permission" });
      const out: Record<string, unknown> = { sub: who.account.subject };
      if (who.profile) profile(who, out);
      if (who.email) {
        out.email = who.account.address;
        out.email_verified = who.policy.verifiedEmail;
      }
      if (who.hd !== null) out.hd = who.hd;
      return json(out);
    },
  });
}

/** Checks a seed/control object's fields against a type spec; throws on anything else. */
function checkFields(what: string, value: unknown, spec: Record<string, "string" | "boolean" | "strings">, required: string[]): Record<string, unknown> {
  if (!isObject(value)) throw new Error(`${what} must be an object`);
  for (const key of Object.keys(value)) if (!(key in spec)) throw new Error(`${what}: unknown field ${JSON.stringify(key)}`);
  for (const key of required) if (value[key] === undefined) throw new Error(`${what}: ${key} is required`);
  for (const [key, type] of Object.entries(spec)) {
    const v = value[key];
    if (v === undefined) continue;
    const ok =
      type === "strings" ? Array.isArray(v) && v.every((s) => typeof s === "string") : type === "boolean" ? typeof v === "boolean" : typeof v === "string";
    if (!ok) throw new Error(`${what}: ${key} has the wrong type`);
  }
  return value;
}

const ACCOUNT_SPEC = {
  email: "string",
  id: "string",
  name: "string",
  givenName: "string",
  familyName: "string",
  picture: "string",
  locale: "string",
  verifiedEmail: "boolean",
  deniedScopes: "strings",
  denyConsent: "boolean",
  aliases: "strings",
  tenant: "string",
} as const;

function registerSeed(ctx: ModuleContext, slot: Slot): void {
  ctx.seedSection("googleOAuth", (value) => {
    if (!isObject(value)) throw new Error("googleOAuth must be an object");
    for (const key of Object.keys(value)) {
      if (key !== "clients" && key !== "accounts") throw new Error(`googleOAuth: unknown field ${JSON.stringify(key)}`);
    }
    const clients = value.clients ?? [];
    const accounts = value.accounts ?? [];
    if (!Array.isArray(clients) || !Array.isArray(accounts)) throw new Error("googleOAuth: clients and accounts must be lists");
    const state = slot.get();
    const added: string[] = [];
    clients.forEach((c: unknown, i) => {
      const f = checkFields(`googleOAuth.clients[${i}]`, c, { clientId: "string", clientSecret: "string", type: "string", redirectUris: "strings" }, [
        "clientId",
        "clientSecret",
      ]);
      const type = (f.type ?? "web") as string;
      if (type !== "web" && type !== "installed") throw new Error(`googleOAuth.clients[${i}]: type must be web or installed`);
      const redirectUris = (f.redirectUris ?? []) as string[];
      if (type === "web" && redirectUris.length === 0) throw new Error(`googleOAuth.clients[${i}]: a web client needs redirectUris`);
      const clientId = f.clientId as string;
      if (own(state.clients, clientId)) throw new Error(`googleOAuth.clients[${i}]: client ${clientId} already exists`);
      state.clients[clientId] = { clientId, clientSecret: f.clientSecret as string, type, redirectUris };
      added.push(clientId);
    });
    const seeded = accounts.map((a: unknown, i) => {
      const what = `googleOAuth.accounts[${i}]`;
      const f = checkFields(what, a, ACCOUNT_SPEC, ["email"]);
      const attributes: Record<string, Json> = {};
      for (const k of ["givenName", "familyName", "picture", "locale", "verifiedEmail", "denyConsent"] as const) {
        if (f[k] !== undefined) attributes[k] = f[k] as Json;
      }
      if (f.deniedScopes !== undefined) attributes.deniedScopes = checkDeniedScopes(f.deniedScopes, `${what}.deniedScopes`);
      return ctx.directory.addAccount({
        provider: PROVIDER,
        address: f.email as string,
        ...(f.id === undefined ? {} : { subject: f.id as string }),
        ...(f.name === undefined ? {} : { displayName: f.name as string }),
        ...(f.tenant === undefined ? {} : { tenant: f.tenant as string }),
        ...(f.aliases === undefined ? {} : { aliases: f.aliases as string[] }),
        attributes,
      });
    });
    return { clients: added, accounts: seeded };
  });
}

function registerControl(ctx: ModuleContext, slot: Slot, respond: TokenResponder): void {
  const googleAccount = (address: unknown): Account => {
    if (typeof address !== "string") throw badControl("invalid_request", "address must be a string");
    const account = ctx.directory.findAccount(PROVIDER, address);
    if (!account) throw badControl("unknown_account", `no Google account answers to ${address}`);
    return account;
  };
  const optionalAccount = (body: unknown, what: string): Account | null => {
    if (body === undefined) return null;
    const f = checked(what, body, { address: "string" }, []);
    return f.address === undefined ? null : googleAccount(f.address);
  };
  const checked: typeof checkFields = (what, value, spec, required) => {
    try {
      return checkFields(what, value, spec, required);
    } catch (err) {
      throw badControl("invalid_request", err instanceof Error ? err.message : String(err));
    }
  };

  ctx.control({
    method: "POST",
    path: "/__fake/google/oauth/grants",
    handler: async ({ json: body }) => {
      const f = checked("grant", await body(), { address: "string", clientId: "string", scopes: "strings", accessType: "string" }, [
        "address",
        "clientId",
        "scopes",
      ]);
      const account = googleAccount(f.address);
      const state = slot.get();
      const client = own(state.clients, f.clientId as string);
      if (!client) throw badControl("unknown_client", `no client ${String(f.clientId)}`);
      const parsed = parseScopes((f.scopes as string[]).join(" "));
      if (parsed.kind !== "ok" || parsed.scopes.length === 0) throw badControl("invalid_scope", "scopes must be a non-empty list of modelled scopes");
      const accessType = f.accessType ?? "offline";
      if (accessType !== "offline" && accessType !== "online") throw badControl("invalid_request", "accessType must be offline or online");
      const grant = consent(state, ctx.ids, client.clientId, account.subject, parsed.scopes);
      return respond(grant, issueTokens(state, ctx.ids, ctx.clock.now(), grant, parsed.scopes, accessType === "offline"), null);
    },
  });

  ctx.control({
    method: "PUT",
    path: "/__fake/google/oauth/consent",
    handler: async ({ json: body }) => {
      const f = checked("consent", await body(), { address: "string", deniedScopes: "strings", denyConsent: "boolean" }, ["address"]);
      const account = googleAccount(f.address);
      let denied: string[] | undefined;
      if (f.deniedScopes !== undefined) {
        try {
          denied = checkDeniedScopes(f.deniedScopes, "deniedScopes");
        } catch (err) {
          throw badControl("invalid_request", err instanceof Error ? err.message : String(err));
        }
      }
      if (denied !== undefined) account.attributes.deniedScopes = denied;
      if (f.denyConsent !== undefined) account.attributes.denyConsent = f.denyConsent as boolean;
      const policy = accountPolicy(account);
      return json({ address: account.address, deniedScopes: policy.deniedScopes, denyConsent: policy.denyConsent });
    },
  });

  ctx.control({
    method: "POST",
    path: "/__fake/google/oauth/revoke-grants",
    handler: async ({ json: body }) => {
      const account = optionalAccount(await body(), "revoke-grants");
      const state = slot.get();
      const grants = Object.values(state.grants).filter((g) => account === null || g.subject === account.subject);
      for (const g of grants) revokeGrant(state, g.id);
      return json({ revoked: grants.length });
    },
  });

  ctx.control({
    method: "POST",
    path: "/__fake/google/oauth/expire-access-tokens",
    handler: async ({ json: body }) => {
      const account = optionalAccount(await body(), "expire-access-tokens");
      const state = slot.get();
      const now = ctx.clock.now();
      let expired = 0;
      for (const token of Object.keys(state.accessTokens)) {
        const live = liveAccessToken(state, token, now);
        if (!live || (account !== null && live.grant.subject !== account.subject)) continue;
        live.record.expiresAtMs = now;
        expired++;
      }
      return json({ expired });
    },
  });
}
