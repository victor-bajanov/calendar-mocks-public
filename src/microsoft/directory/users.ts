/**
 * Directory users as Graph renders them, and the `$select` and `$filter`
 * the `/users` routes take.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import type { Account } from "../../core/store.ts";
import { mailOf } from "../entra/identity.ts";
import { GraphInputError } from "../graph-calendar/wire.ts";

/** What `GET /users/{id}` returns without `$select`. */
export const DEFAULT_USER_PROPERTIES = [
  "businessPhones",
  "displayName",
  "givenName",
  "jobTitle",
  "mail",
  "mobilePhone",
  "officeLocation",
  "preferredLanguage",
  "surname",
  "userPrincipalName",
  "id",
] as const;

export const USER_PROPERTIES = [...DEFAULT_USER_PROPERTIES, "userType", "accountEnabled", "proxyAddresses"] as const;

const FILTERABLE = ["id", "mail", "userPrincipalName", "displayName", "givenName", "surname", "userType"] as const;

const badRequest = (message: string) => new GraphInputError("Request_BadRequest", message);

export { mailOf };

function properties(account: Account): Record<string, unknown> {
  const str = (k: string) => (typeof account.attributes[k] === "string" ? account.attributes[k] : null);
  const mail = account.attributes.mail === null ? null : mailOf(account);
  return {
    businessPhones: [],
    displayName: account.displayName,
    givenName: str("givenName"),
    jobTitle: str("jobTitle"),
    mail,
    mobilePhone: null,
    officeLocation: null,
    preferredLanguage: null,
    surname: str("surname"),
    userPrincipalName: account.address,
    id: account.subject,
    userType: "Member",
    accountEnabled: true,
    proxyAddresses: [...(mail ? [`SMTP:${mail}`] : []), ...account.aliases.filter((a) => a !== mail?.toLowerCase()).map((a) => `smtp:${a}`)],
  };
}

export function parseUserSelect(raw: string | null): string[] | null {
  if (raw === null || raw.trim() === "") return null;
  const out: string[] = [];
  for (const name of raw.split(",").map((s) => s.trim())) {
    const known = USER_PROPERTIES.find((p) => p.toLowerCase() === name.toLowerCase());
    if (!known) throw badRequest(`Parsing OData Select and Expand failed: Could not find a property named '${name}' on type 'microsoft.graph.user'.`);
    if (!out.includes(known)) out.push(known);
  }
  return out;
}

export function renderUser(account: Account, select: string[] | null): Record<string, unknown> {
  const all = properties(account);
  const out: Record<string, unknown> = {};
  for (const k of select ?? DEFAULT_USER_PROPERTIES) out[k] = all[k];
  return out;
}

type Token = { kind: "lparen" | "rparen" | "word" | "string" | "other"; text: string };

function tokenize(src: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  while (i < src.length) {
    const ch = src[i]!;
    if (/\s/.test(ch)) {
      i++;
    } else if (ch === "(" || ch === ")") {
      out.push({ kind: ch === "(" ? "lparen" : "rparen", text: ch });
      i++;
    } else if (ch === "'") {
      let j = i + 1;
      let value = "";
      for (;;) {
        if (j >= src.length) throw badRequest("Invalid filter clause: unterminated string literal.");
        if (src[j] === "'") {
          if (src[j + 1] === "'") {
            value += "'";
            j += 2;
            continue;
          }
          break;
        }
        value += src[j];
        j++;
      }
      out.push({ kind: "string", text: value });
      i = j + 1;
    } else {
      const m = /^[A-Za-z_][A-Za-z0-9_./]*/.exec(src.slice(i));
      if (m) {
        out.push({ kind: "word", text: m[0] });
        i += m[0].length;
      } else {
        out.push({ kind: "other", text: ch });
        i++;
      }
    }
  }
  return out;
}

type Predicate = (a: Account) => boolean;

/**
 * `$filter` on users: `<property> eq '<value>'` clauses (string equality,
 * case-insensitive) on id, mail, userPrincipalName, displayName,
 * givenName, surname, userType, joined by `and` / `or`, with parentheses.
 * Functions, lambdas and other operators are 501; a malformed clause 400.
 */
export function parseUserFilter(raw: string | null): Predicate | null {
  if (raw === null || raw.trim() === "") return null;
  const tokens = tokenize(raw);
  let pos = 0;
  const peek = () => tokens[pos];
  const malformed = () => badRequest(`Invalid filter clause: ${raw}`);
  const keyword = (w: string) => peek()?.kind === "word" && peek()!.text.toLowerCase() === w;

  const factor = (): Predicate => {
    const t = peek();
    if (!t) throw malformed();
    if (t.kind === "lparen") {
      pos++;
      const inner = expr();
      if (peek()?.kind !== "rparen") throw malformed();
      pos++;
      return inner;
    }
    if (t.kind !== "word") throw malformed();
    pos++;
    if (t.text.includes("/") || peek()?.kind === "lparen") {
      throw new FakeUnimplementedError({ kind: "query_parameter", parameter: "$filter", what: `$filter ${JSON.stringify(raw)} on users (only 'eq' clauses are modelled)` });
    }
    const prop = FILTERABLE.find((p) => p.toLowerCase() === t.text.toLowerCase());
    if (!prop) throw badRequest(`Property '${t.text}' does not exist as a declared property or extension property.`);
    const op = peek();
    if (op?.kind !== "word") throw malformed();
    if (op.text.toLowerCase() !== "eq") {
      throw new FakeUnimplementedError({ kind: "query_parameter", parameter: "$filter", what: `$filter operator ${JSON.stringify(op.text)} on users (only 'eq' is modelled)` });
    }
    pos++;
    const lit = peek();
    if (lit?.kind !== "string") throw malformed();
    pos++;
    const want = lit.text.toLowerCase();
    return (a) => {
      const v = properties(a)[prop];
      return typeof v === "string" && v.toLowerCase() === want;
    };
  };
  const term = (): Predicate => {
    let p = factor();
    while (keyword("and")) {
      pos++;
      const l = p;
      const r = factor();
      p = (a) => l(a) && r(a);
    }
    return p;
  };
  const expr = (): Predicate => {
    let p = term();
    while (keyword("or")) {
      pos++;
      const l = p;
      const r = term();
      p = (a) => l(a) || r(a);
    }
    return p;
  };
  const result = expr();
  if (pos !== tokens.length) throw malformed();
  return result;
}
