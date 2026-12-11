/**
 * Fixed values of the Microsoft identity platform (v2.0 endpoint) as the
 * fake models it. The two GUIDs are Microsoft's public, well-known ids (the
 * personal-account tenant and the Graph application), not anyone's data.
 */

/** The provider name Microsoft accounts and tenants carry in the directory. */
export const MICROSOFT_PROVIDER = "microsoft";

/** The Entra sign-in host. */
export const ENTRA_LOGIN_HOST = "login.microsoftonline.com";

/** The tenant every personal Microsoft account (MSA) signs in from. */
export const CONSUMER_TENANT_ID = "9188040d-6c67-4c5b-b112-36a304b66dad";

/** Microsoft Graph's application id: the `aud` of a Graph access token. */
export const GRAPH_APP_ID = "00000003-0000-0000-c000-000000000000";

/** The Graph resource; full-form scopes are this plus `/` plus a permission. */
export const GRAPH_RESOURCE = "https://graph.microsoft.com";

/** Access token lifetime (`expires_in`). Entra varies it (60–90 min); the fake doesn't. */
export const ACCESS_TOKEN_LIFETIME_S = 3599;

/** id_token lifetime: `exp` is `iat` plus this. */
export const ID_TOKEN_LIFETIME_S = 3600;

/** How long an authorization code can be redeemed. */
export const CODE_LIFETIME_MS = 10 * 60_000;

/** How long a refresh token works after it was issued (no sliding window). */
export const REFRESH_TOKEN_LIFETIME_MS = 90 * 86_400_000;

/** The `kid` in every token header. There is no key behind it (see jwt.ts). */
export const FAKE_KEY_ID = "calendar-mocks-entra-1";

/** `signInAudience` values an application registration may carry. */
export const SIGN_IN_AUDIENCES = ["AzureADandPersonalMicrosoftAccount", "AzureADMultipleOrgs", "PersonalMicrosoftAccount"] as const;
export type SignInAudience = (typeof SIGN_IN_AUDIENCES)[number];
