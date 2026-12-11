# Google OAuth 2.0 (`google.oauth`)

Mount `googleOAuth`. Hosts: `accounts.google.com`, `oauth2.googleapis.com`,
`www.googleapis.com`, `openidconnect.googleapis.com`.

| Endpoint | Modelled |
|---|---|
| `GET /o/oauth2/v2/auth` | `client_id`, `redirect_uri`, `response_type=code`, `scope`, `state`, `access_type`, `prompt` (`none`/`consent`/`select_account`), `include_granted_scopes`, `login_hint`, `nonce`, `code_challenge`, `code_challenge_method` (`S256`/`plain`) |
| `POST /token` | `authorization_code` (PKCE checked, single use, 10 min), `refresh_token` (no rotation); client auth by body or HTTP Basic; form bodies only. `client_credentials` is `400 unsupported_grant_type`, as on Google; jwt-bearer, device and token-exchange grants are a 501 |
| `POST /revoke` | `token` in the body or query; either token kind revokes the whole user-client grant |
| `GET /oauth2/v2/userinfo` | `id`, `email`, `verified_email`, profile fields, `hd` |
| `GET /v1/userinfo` (OIDC) | `sub`, profile claims, `email`, `email_verified`, `hd` |

## Sign-in

Headless: authorize auto-approves as the account `login_hint` names
(address, alias or subject id), else the control plane's next sign-in
(`PUT /__fake/next-sign-in`), and redirects with Google's callback params
(`state`, `code`, `scope`, `authuser`, `hd`, `prompt`). Request errors before
the redirect is trusted are an HTML "Error 400: …" page, as Google shows.
Nobody to sign in as is `400 fake_no_sign_in`; an unknown `login_hint` is
`400 fake_unknown_account`.

Consent follows Google: a refresh token is returned only for
`access_type=offline` on the first consent or with `prompt=consent`;
`include_granted_scopes=true` adds the grant's earlier scopes; `email` and
`profile` come back as `…/userinfo.email` and `…/userinfo.profile`.

## Seed and control

```json
{"googleOAuth": {
  "clients": [{"clientId": "c", "clientSecret": "s", "type": "web", "redirectUris": ["https://app.example.test/cb"]},
              {"clientId": "d", "clientSecret": "s", "type": "installed"}],
  "accounts": [{"email": "a@example.test", "name": "A", "deniedScopes": ["https://www.googleapis.com/auth/calendar.acls"]}]
}}
```

An `installed` client also accepts any loopback redirect port. Accounts are
directory accounts of provider `google` (the core `accounts` section works
too, with the same attributes); subjects are 21-digit numeric ids.
Attributes: `verifiedEmail` (default true), `deniedScopes` (the partial
grant: scopes the user unticks), `denyConsent` (Cancel → `access_denied`),
`givenName`, `familyName`, `picture`, `locale`.

- `POST /__fake/google/oauth/grants {address, clientId, scopes, accessType?}`:
  mint tokens without the redirect dance (returns a token response).
- `PUT /__fake/google/oauth/consent {address, deniedScopes?, denyConsent?}`
- `POST /__fake/google/oauth/revoke-grants {address?}` → `{revoked}`
- `POST /__fake/google/oauth/expire-access-tokens {address?}` → `{expired}`

## Quirks

Scoped by the grant's account (routes `google.oauth/token`,
`google.oauth/authorize`):

- `refresh_invalid_grant`: a refresh answers 400 `invalid_grant` "Token has
  been expired or revoked.". The grant itself is untouched (use
  `revoke-grants` for a real revocation).
- `refresh_interaction_required`: a refresh answers Google's reauth error,
  400 `invalid_grant` "reauth related error (invalid_rapt)" with
  `error_subtype: invalid_rapt` (a Workspace session-length policy).
- `partial_scope_grant {scopes}`: when the consent page shows, the user
  unticks `scopes`, so the redirect's `scope`, the token response, the
  id_token and userinfo lack them. A silent or already-covered sign-in shows
  no page and withholds nothing. Scopes Google doesn't model are ignored.

Entra defines the same three names.

## For other Google modules

`googleBearer(ctx)` returns `auth(request, {anyOf?})` → `{account, scopes,
clientId, token}`, or throws Google's API errors: 401 "Login Required" /
"Invalid Credentials" (expiry on the fake clock), 403
`ACCESS_TOKEN_SCOPE_INSUFFICIENT` with `WWW-Authenticate`. The 403's
ErrorInfo `metadata` names the service (`calendar-json.googleapis.com`,
`gmail.googleapis.com`) and, for the Calendar routes and Gmail's
`messages.send`/`list`/`get`, the RPC method (`calendar.v3.Events.List`,
`caribou.api.proto.MailboxService.SendMessage`); other calls name the
service only.

## Known divergences

- `id_token`s have Google's header and claims but a filler signature: they
  are not verifiable, and no JWKS is served.
- Error descriptions are Google's documented or commonly observed strings;
  the revoke success body (`{}`), the OIDC userinfo error bodies and
  whether a failed exchange burns the code are unconfirmed until recordings
  (a failed exchange leaves the code usable here).
- Not modelled: Google's 100-refresh-token limit, refresh-token expiry for
  apps in testing, reuse-of-code token revocation.
