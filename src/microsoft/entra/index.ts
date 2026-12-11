/** Entra (Microsoft identity platform v2.0): the module and what other Microsoft modules use. */

export {
  ACCESS_TOKEN_LIFETIME_S,
  CODE_LIFETIME_MS,
  CONSUMER_TENANT_ID,
  ENTRA_LOGIN_HOST,
  GRAPH_APP_ID,
  GRAPH_RESOURCE,
  ID_TOKEN_LIFETIME_S,
  MICROSOFT_PROVIDER,
  REFRESH_TOKEN_LIFETIME_MS,
  SIGN_IN_AUDIENCES,
  type SignInAudience,
} from "./constants.ts";
export { createEntraModule, entra, type EntraApplication, type EntraOptions, type EntraState } from "./module.ts";
export { authenticateGraphRequest, graphError, requireGraphScope, type GraphAuthDeps, type GraphPrincipal } from "./graph-auth.ts";
export { identityOf, type EntraIdentity } from "./identity.ts";
export { GRAPH_PERMISSIONS, OIDC_SCOPES } from "./scopes.ts";
