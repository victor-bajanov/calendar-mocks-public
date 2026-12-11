/**
 * The OData subset Graph's message lists take: `$filter` (the clauses
 * below, joined by `and`), `$orderby` (date and subject properties),
 * `$search` (a phrase, alone), `$top` and `$skip`. A clause or function it
 * doesn't model is a 501; a malformed literal is Graph's 400.
 *
 * Exchange refuses a sort it can't serve from the filter's index: the
 * `$orderby` properties must lead the `$filter`, in the same order
 * (400 `InefficientFilter`). The fake enforces that, since a client that
 * passes here and fails live is what the fake exists to prevent.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import type { MailMessage } from "../../shared/mailbox.ts";
import { MailInputError, senderOf } from "./message.ts";

export interface FilterClause {
  /** The root property, canonical (`sentDateTime`, `from`, `toRecipients`...). */
  property: string;
  test: (m: MailMessage) => boolean;
}

export interface OrderKey {
  property: "sentDateTime" | "receivedDateTime" | "subject";
  descending: boolean;
}

export interface ListQuery {
  filter: FilterClause[];
  orderBy: OrderKey[] | null;
  search: string | null;
  top: number;
  skip: number;
}

const DEFAULT_TOP = 10;
const MAX_TOP = 1000;

const badRequest = (message: string) => new MailInputError(400, "BadRequest", message);
const unmodelled = (what: string) => new FakeUnimplementedError({ kind: "query_parameter", what });

const DATE_PROPS = ["sentDateTime", "receivedDateTime"] as const;
const STRING_PROPS = ["subject", "from/emailAddress/address", "sender/emailAddress/address", "internetMessageId", "conversationId"] as const;
const BOOL_PROPS = ["hasAttachments", "isRead", "isDraft"] as const;
const RECIPIENT_PROPS = ["toRecipients", "ccRecipients", "bccRecipients"] as const;

const canonical = <T extends string>(list: readonly T[], name: string): T | undefined => list.find((p) => p.toLowerCase() === name.toLowerCase());
const unquote = (s: string) => s.replace(/''/g, "'");
const STR = "'((?:[^']|'')*)'";

/** Splits on a top-level keyword (`and`, `or`), outside quotes and parentheses. */
function splitTopLevel(raw: string, keyword: string): string[] {
  const parts: string[] = [];
  let depth = 0;
  let quoted = false;
  let start = 0;
  const kw = ` ${keyword} `;
  for (let i = 0; i < raw.length; i++) {
    const c = raw[i]!;
    if (c === "'") quoted = !quoted;
    else if (!quoted && c === "(") depth++;
    else if (!quoted && c === ")") depth--;
    else if (!quoted && depth === 0 && raw.slice(i, i + kw.length).toLowerCase() === kw) {
      parts.push(raw.slice(start, i));
      start = i + kw.length;
      i += kw.length - 1;
    }
  }
  parts.push(raw.slice(start));
  return parts.map((p) => p.trim());
}

function stripParens(s: string): string {
  while (s.startsWith("(") && s.endsWith(")")) {
    let depth = 0;
    let wraps = true;
    for (let i = 0; i < s.length; i++) {
      if (s[i] === "(") depth++;
      else if (s[i] === ")") depth--;
      if (depth === 0 && i < s.length - 1) {
        wraps = false;
        break;
      }
    }
    if (!wraps) break;
    s = s.slice(1, -1).trim();
  }
  return s;
}

const ISO = /^\d{4}-\d\d-\d\dT\d\d:\d\d(?::\d\d(?:\.\d{1,7})?)?(?:Z|[+-]\d\d:\d\d)$/i;

function parseInstant(literal: string): number {
  if (!ISO.test(literal)) throw badRequest(`Invalid filter clause: The DateTimeOffset text '${literal}' should be in format 'yyyy-mm-ddThh:mm:ss('.'s+)?(zzzzzz)?' and each field value is within valid range.`);
  // Date.parse takes at most millisecond precision; Graph sends up to seven digits.
  const ms = Date.parse(literal.replace(/(\.\d{3})\d+/, "$1"));
  if (Number.isNaN(ms)) throw badRequest(`Invalid filter clause: '${literal}' is not a valid DateTimeOffset.`);
  return ms;
}

function compare(op: string, a: number, b: number): boolean {
  switch (op) {
    case "eq": return a === b;
    case "ne": return a !== b;
    case "gt": return a > b;
    case "ge": return a >= b;
    case "lt": return a < b;
    default: return a <= b;
  }
}

function stringValue(m: MailMessage, prop: (typeof STRING_PROPS)[number]): string {
  switch (prop) {
    case "subject": return m.subject;
    case "from/emailAddress/address": return m.from.address;
    case "sender/emailAddress/address": return senderOf(m).address;
    case "internetMessageId": return m.messageId;
    default: return m.threadId;
  }
}

const rootOf = (prop: string) => prop.split("/")[0]!;

function parseClause(raw: string): FilterClause {
  const clause = stripParens(raw);
  let match = new RegExp(`^(\\w+)\\s+(eq|ne|gt|ge|lt|le)\\s+(\\S+)$`, "i").exec(clause);
  const dateProp = match && canonical(DATE_PROPS, match[1]!);
  if (match && dateProp) {
    const op = match[2]!.toLowerCase();
    const at = parseInstant(match[3]!);
    const get = (m: MailMessage) => Math.floor((dateProp === "sentDateTime" ? m.sentAtMs : m.receivedAtMs) / 1000) * 1000;
    return { property: dateProp, test: (m) => compare(op, get(m), at) };
  }
  const boolProp = match && canonical(BOOL_PROPS, match[1]!);
  if (match && boolProp && /^(true|false)$/i.test(match[3]!) && /^(eq|ne)$/i.test(match[2]!)) {
    const want = match[3]!.toLowerCase() === "true";
    const eq = match[2]!.toLowerCase() === "eq";
    const get = (m: MailMessage) => (boolProp === "hasAttachments" ? m.attachments.some((a) => !a.inline) : boolProp === "isRead" ? m.read : false);
    return { property: boolProp, test: (m) => (get(m) === want) === eq };
  }
  match = new RegExp(`^([\\w/]+)\\s+(eq|ne)\\s+${STR}$`, "i").exec(clause);
  const strProp = match && canonical(STRING_PROPS, match[1]!);
  if (match && strProp) {
    const value = unquote(match[3]!).toLowerCase();
    const eq = match[2]!.toLowerCase() === "eq";
    return { property: rootOf(strProp), test: (m) => (stringValue(m, strProp).toLowerCase() === value) === eq };
  }
  match = new RegExp(`^(contains|startswith|endswith)\\(\\s*([\\w/]+)\\s*,\\s*${STR}\\s*\\)$`, "i").exec(clause);
  const fnProp = match && canonical(STRING_PROPS, match[2]!);
  if (match && fnProp) {
    const fn = match[1]!.toLowerCase();
    const value = unquote(match[3]!).toLowerCase();
    return {
      property: rootOf(fnProp),
      test: (m) => {
        const v = stringValue(m, fnProp).toLowerCase();
        return fn === "contains" ? v.includes(value) : fn === "startswith" ? v.startsWith(value) : v.endsWith(value);
      },
    };
  }
  match = new RegExp(`^(\\w+)/any\\(\\s*(\\w+)\\s*:\\s*(\\w+)/emailAddress/address\\s+eq\\s+${STR}\\s*\\)$`, "i").exec(clause);
  const recProp = match && canonical(RECIPIENT_PROPS, match[1]!);
  if (match && recProp && match[2] === match[3]) {
    const value = unquote(match[4]!).toLowerCase();
    const field = recProp === "toRecipients" ? "to" : recProp === "ccRecipients" ? "cc" : "bcc";
    return { property: recProp, test: (m) => m[field].some((a) => a.address === value) };
  }
  throw unmodelled(`$filter clause ${JSON.stringify(clause)} on a Graph message list`);
}

export function parseFilter(raw: string | null): FilterClause[] {
  if (raw === null || raw.trim() === "") return [];
  const ors = splitTopLevel(raw.trim(), "or");
  if (ors.length > 1) throw unmodelled(`$filter with "or": ${JSON.stringify(raw)}`);
  return splitTopLevel(stripParens(raw.trim()), "and").map(parseClause);
}

export function parseOrderBy(raw: string | null): OrderKey[] | null {
  if (raw === null || raw.trim() === "") return null;
  return raw.split(",").map((part) => {
    const m = /^\s*(\w+)(?:\s+(asc|desc))?\s*$/i.exec(part);
    const property = m && canonical(["sentDateTime", "receivedDateTime", "subject"] as const, m[1]!);
    if (!m || !property) throw unmodelled(`$orderby ${JSON.stringify(part.trim())} on a Graph message list`);
    return { property, descending: (m[2] ?? "asc").toLowerCase() === "desc" };
  });
}

function parseCount(raw: string | null, name: string, min: number, max: number, fallback: number): number {
  if (raw === null) return fallback;
  if (!/^\d+$/.test(raw.trim())) throw badRequest(`Invalid ${name} value '${raw}'.`);
  const n = Number(raw.trim());
  if (n < min || n > max) throw badRequest(`Invalid ${name} value '${raw}': it must be between ${min} and ${max}.`);
  return n;
}

export function parseListQuery(params: URLSearchParams): ListQuery {
  const rawSearch = params.get("$search");
  const filter = parseFilter(params.get("$filter"));
  const orderBy = parseOrderBy(params.get("$orderby"));
  let search: string | null = null;
  if (rawSearch !== null) {
    if (params.has("$filter")) throw badRequest("The query parameter '$filter' is not supported with '$search'.");
    if (params.has("$orderby")) throw badRequest("The query parameter '$orderby' is not supported with '$search'.");
    const phrase = /^"(.*)"$/.exec(rawSearch.trim())?.[1] ?? rawSearch.trim();
    if (phrase.includes(":") || /\s(AND|OR|NOT)\s/.test(phrase)) throw unmodelled(`$search ${JSON.stringify(rawSearch)} (only a plain phrase is modelled)`);
    search = phrase;
  }
  if (orderBy !== null && filter.length > 0) {
    const leads = orderBy.every((k, i) => filter[i]?.property === k.property);
    if (!leads) throw new MailInputError(400, "InefficientFilter", "The restriction or sort order is too complex for this operation.");
  }
  return {
    filter,
    orderBy,
    search,
    top: parseCount(params.get("$top"), "$top", 1, MAX_TOP, DEFAULT_TOP),
    skip: parseCount(params.get("$skip"), "$skip", 0, Number.MAX_SAFE_INTEGER, 0),
  };
}

/** Sorts in place by the keys; default `receivedDateTime desc`. Stable. */
export function sortMessages(messages: MailMessage[], orderBy: OrderKey[] | null): MailMessage[] {
  const keys = orderBy ?? [{ property: "receivedDateTime", descending: true }];
  const value = (m: MailMessage, p: OrderKey["property"]): number | string =>
    p === "subject" ? m.subject.toLowerCase() : p === "sentDateTime" ? m.sentAtMs : m.receivedAtMs;
  return messages.sort((a, b) => {
    for (const k of keys) {
      const va = value(a, k.property);
      const vb = value(b, k.property);
      if (va !== vb) return (va < vb ? -1 : 1) * (k.descending ? -1 : 1);
    }
    return 0;
  });
}
