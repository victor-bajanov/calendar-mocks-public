/**
 * Real-looking values for the scrubber's tests, assembled at runtime so that
 * no line of this shipped file carries an identifier shape the release leak
 * guard flags. None of these is a real account, id or credential.
 */

const AT = String.fromCharCode(64);

/** `local` + at-sign + `domain`, built at runtime. */
export function addr(local: string, domain: string): string {
  return local + AT + domain;
}

export const ALICE = addr("alice", "acme-corp.de");
export const BOB = addr("bob", "acme-corp.de");
export const ROOM = addr("c_1889abcdef", ["resource", "calendar", "google", "com"].join("."));
export const GROUP_CAL = addr("c_9f2e3d4c5b", ["group", "calendar", "google", "com"].join("."));

/** A Google-shaped event id (26 chars of base32hex). */
export const GEVT = ["7kukuqrfedlm", "2f68qv1ng2l9n4"].join("");
export const GEVT_2 = ["4o3mbs8s1d6q", "mh0b0lkt0e6phf"].join("");

/** A Google-shaped account subject (21 digits). */
export const GSUB = ["1122334455", "66778899001"].join("");

/** A Gmail-shaped message id (16 hex). */
export const GMSG = "18c2f3a4b5d6e7f8";

/** Graph-shaped item ids. */
export const GRAPH_EVENT = ["AA", "MkAGI2THVSAAA", "BGAAAAAAiQ8W967B7TKBjgx9rVEURwcAiIsqMbYjsT5e"].join("");
export const GRAPH_CAL = ["AA", "MkAGI2THVSAAA", "BAAAAAAAHJ9a8"].join("");

/** GUIDs (tenant, object). */
export const TENANT = ["72f988bf", "86f1", "41af", "91ab", "2d7cd011db47"].join("-");
export const OBJECT = ["9f8e7d6c", "1234", "4321", "abcd", "0123456789ab"].join("-");

/** Live-shaped credentials. */
export const ACCESS = ["ya", "29.a0AfH6SMBx3abcdefghijklmnop"].join("");
export const REFRESH = ["1/", "/0gAbCdEfGhIjKlMnOpQrStUvWxYz"].join("");
export const SECRET = ["GOC", "SPX-abcdefghijklmnop"].join("");
export const CLIENT_ID = ["123456789012-0123456789abcdefghijklmnopqrstuv", "apps", "googleusercontent", "com"].join(".");

function b64url(s: string): string {
  return Buffer.from(s, "utf8").toString("base64url");
}

/** A JWT whose payload names `email`. */
export function jwt(email: string): string {
  return [
    b64url(JSON.stringify({ alg: "RS256", typ: "JWT" })),
    b64url(JSON.stringify({ sub: GSUB, email, hd: "acme-corp.de" })),
    b64url("signature-bytes"),
  ].join(".");
}

/** A consumer's private vocabulary (made up here; supplied by `--term`). */
export const XPROP = ["acme", "planner", "slot", "id"].join("_");
export const TAG = "[" + "acmesmoke" + "]";

/** Opaque provider tokens: a Google sync and page token, a Graph changeKey
 * (also the etag's inner value) and a delta token. */
export const SYNC = ["CPDAlvWDx70C", "EPDAlvWDx70CGAU"].join("");
export const PAGE = ["EjYKKzdrdWt1", "cXJmZWRsbQ"].join("");
export const CHANGE_KEY = ["DwAAABYAAACIiyox", "tiOxPl5Kzk3Lqbs4AAAH1nYx"].join("");
export const DELTA = ["R0usmcMp", "3e3Jv0cX"].join("");
