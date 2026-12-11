# Entra (`entra`)

The identity platform's v2.0 authorization code flow on
`login.microsoftonline.com/{tenant}/oauth2/v2.0/authorize` and `/token`,
headless. Mount it with `createFake({ modules: [entra] })` (or
`createEntraModule({ graphPermissions })` to accept more Graph permissions).

- **Tenants** (`{tenant}` segment): `common`, `organizations`, `consumers`,
  a seeded tenant's GUID or domain. Unknown is `AADSTS90002`.
- **authorize** auto-approves the `login_hint` account, else the next
  sign-in (`PUT /__fake/next-sign-in`); with neither it is a 501 (no
  interactive page). An unknown client or redirect URI is Entra's error
  page (400, not redirected); protocol errors redirect with `error`,
  `error_description` (`AADSTS…`) and `state`. Models `response_type=code`,
  `response_mode` (`query`, `fragment`, `form_post`), PKCE (`S256`,
  `plain`), `nonce`, `prompt` (`login`, `select_account`, `consent`,
  `none`), the app's `signInAudience`, and consent (incremental, per app
  and account). Loopback `http` redirect URIs match on any port.
- **token** (form POST): `authorization_code` (single use, 10 minutes,
  redirect URI and PKCE checked; a failed client authentication doesn't
  spend the code; redemption is atomic under concurrency) and
  `refresh_token`, which **rotates**: each use returns a new refresh token,
  and, as on the live service, the old one keeps working until it expires
  (90 days on the fake's clock) or its grant is revoked, so concurrent
  refreshes with one token all succeed. Client auth by `client_secret` or HTTP Basic; a public
  client presents none. Errors carry `error`, `error_description`,
  `error_codes`, `timestamp`, `trace_id`, `correlation_id`, `error_uri`.
  Other grant types are a 501.
- **Revoke** (control plane): `POST /__fake/entra/revoke`
  `{address, clientId?}` revokes the account's grant for one app, or for
  every app: its refresh tokens, and any code issued before the revoke and
  not yet redeemed, answer `invalid_grant` `AADSTS50173`, its consent is
  gone, and it answers `{revoked: <refresh tokens revoked>}`.
  Access tokens already issued stay valid until they expire.
- **Tokens** are JWTs with an `RS256` header and a fake signature only the
  fake can check (keyed on the store's id seed; there is no JWKS, so a
  client that verifies signatures can't use them). The id_token carries
  `aud iss iat nbf exp tid oid sub ver`, `nonce`, `name` and
  `preferred_username` (scope `profile`), `email` and `xms_edov` (scope
  `email`, per the account's policy). Access tokens are Graph's
  (`aud` `00000003-0000-0000-c000-000000000000`, `scp`, `appid`).
- **Graph auth**: Graph modules call `authenticateGraphRequest(ctx,
  request)` for the account, tenant, app and scopes behind a bearer token
  (401 `InvalidAuthenticationToken` when it is missing, not the fake's,
  expired or its account is gone), and `requireGraphScope(ctx, request,
  principal, anyOf)` (403 `ErrorAccessDenied`).
- **Quirks** (scoped by the account signing in or refreshing; routes
  `entra/authorize`, `entra/token`): `refresh_invalid_grant` (a refresh
  answers `invalid_grant` `AADSTS50173`, the stored grant untouched),
  `refresh_interaction_required` (`interaction_required` `AADSTS50076`, MFA
  or Conditional Access) and `partial_scope_grant {scopes}` (when the
  consent screen shows, the user withholds `scopes`: the code, token
  `scope`, access token `scp`, id_token claims and the recorded consent
  lack them; scopes Entra doesn't model are ignored, so one activation can
  carry both providers' scopes). The Google OAuth module defines the same
  three names.

Seed (core sections plus `entra`):

```json
{
  "tenants": [{ "id": "00000000-0000-0000-0000-0000000000a1", "provider": "microsoft",
                "kind": "entra", "domain": "contoso.test", "displayName": "Contoso" }],
  "accounts": [
    { "provider": "microsoft", "address": "alice@contoso.test",
      "tenant": "00000000-0000-0000-0000-0000000000a1", "displayName": "Alice" },
    { "provider": "microsoft", "address": "carol@outlook.test", "attributes": { "msa": true } }
  ],
  "entra": { "applications": [{ "clientId": "00000000-0000-0000-0000-0000000000c1",
    "clientSecret": "s", "redirectUris": ["http://127.0.0.1:9000/callback"],
    "signInAudience": "AzureADandPersonalMicrosoftAccount" }] }
}
```

An account's address is its UPN and its subject is its `oid` (minted when
not given; personal accounts' are zero-prefixed). A personal account has no
tenant and `msa: true` (or the consumer tenant as its tenant); its `tid` is
`9188040d-6c67-4c5b-b112-36a304b66dad`. Account `attributes`:

| Attribute | Default | Effect |
|---|---|---|
| `mail` | the address | the `email` claim, and the mailbox's primary SMTP address (Graph `mail`; a sent message's `from`/`sender`; an event's `organizer`) where it differs from the UPN; `null` for none |
| `xmsEdov` | `true` (work), absent (personal) | the `xms_edov` claim; `null` leaves it out |
| `consent.withhold` | `[]` | scopes the account never grants (partial consent) |
| `consent.decline` | `false` | refuses the consent screen: `access_denied`, `error_subcode=cancel` |


## Quirk

`unverified_email_claim` (no params): an id_token that carries `email`
carries no `xms_edov` claim, whatever the account's `xmsEdov` attribute, so
nothing attests the address (seed `xmsEdov: null` for the same per account,
for good). It applies to code and refresh-token redemptions alike, and
spends a use only on a token with an `email` claim. Scope it by the
signed-in account (`accounts`), or by route `entra/token`.
