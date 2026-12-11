/** The Google OAuth 2.0 fake and the bearer helper other Google modules authenticate with. */

export { googleOAuth, HOSTS as GOOGLE_OAUTH_HOSTS } from "./module.ts";
export { googleBearer, type GoogleBearerAuth, type GoogleBearerIdentity, type GoogleBearerOptions } from "./bearer.ts";
export { BASIC_SCOPES as GOOGLE_BASIC_SCOPES, MODELLED_SCOPES as GOOGLE_MODELLED_SCOPES } from "./scopes.ts";
