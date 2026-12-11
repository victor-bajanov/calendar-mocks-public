/**
 * The OData query options the calendar routes model: `$select`, `$expand`
 * (single-value extended properties by id), `$orderby`, `$filter` (a
 * subset), `$top` and `$skip`. Anything outside the subset is a 501, a
 * malformed option Graph's 400.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import { EVENT_PROPERTIES, type StoredEvent } from "./event.ts";
import { GraphInputError, parseGraphDateTime } from "./wire.ts";

const unmodelled = (parameter: string, what: string) => new FakeUnimplementedError({ kind: "behaviour", parameter, what });

/** `$select` as a set of property names, or null when absent. */
export function parseSelect(raw: string | null): Set<string> | null {
  if (raw === null || raw.trim() === "") return null;
  const known = new Set<string>(EVENT_PROPERTIES);
  const out = new Set<string>();
  for (const name of raw.split(",").map((s) => s.trim())) {
    if (name === "singleValueExtendedProperties" || name === "multiValueExtendedProperties") {
      throw unmodelled("$select", `$select of ${name}`);
    }
    if (!known.has(name)) {
      throw new GraphInputError("RequestBroker--ParseUri", `Could not find a property named '${name}' on type 'Microsoft.OutlookServices.Event'.`);
    }
    out.add(name);
  }
  return out;
}

const EXPAND = /^singleValueExtendedProperties\(\$filter=(.+)\)$/i;
const ID_EQ = /^id\s+eq\s+'((?:[^']|'')*)'$/i;

/**
 * `$expand=singleValueExtendedProperties($filter=id eq '…' or id eq '…')`
 * as the set of ids it names (lowercased), or null when absent.
 */
export function parseExpand(raw: string | null): Set<string> | null {
  if (raw === null || raw.trim() === "") return null;
  const m = EXPAND.exec(raw.trim());
  if (!m) throw unmodelled("$expand", `$expand=${raw} (only singleValueExtendedProperties($filter=id eq '…' or …) is modelled)`);
  const ids = new Set<string>();
  for (const clause of m[1]!.split(/\s+or\s+/i)) {
    const c = ID_EQ.exec(clause.trim());
    if (!c) throw unmodelled("$expand", `$expand filter clause ${JSON.stringify(clause)}`);
    ids.add(c[1]!.replace(/''/g, "'").toLowerCase());
  }
  return ids;
}

type Value = string | number | boolean | null;
type Field = { type: "string" | "boolean" | "instant"; get: (ev: StoredEvent) => Value | Value[] };

const FIELDS: Record<string, Field> = {
  id: { type: "string", get: (ev) => [ev.immutableId, ev.restId] },
  iCalUId: { type: "string", get: (ev) => ev.iCalUId },
  subject: { type: "string", get: (ev) => ev.subject },
  showAs: { type: "string", get: (ev) => ev.showAs },
  sensitivity: { type: "string", get: (ev) => ev.sensitivity },
  type: { type: "string", get: (ev) => ev.type ?? "singleInstance" },
  importance: { type: "string", get: () => "normal" },
  transactionId: { type: "string", get: (ev) => ev.transactionId },
  isCancelled: { type: "boolean", get: (ev) => ev.isCancelled },
  isAllDay: { type: "boolean", get: (ev) => ev.isAllDay },
  isOrganizer: { type: "boolean", get: (ev) => ev.isOrganizer },
  isOnlineMeeting: { type: "boolean", get: (ev) => ev.isOnlineMeeting },
  "start/dateTime": { type: "instant", get: (ev) => ev.startMs },
  "end/dateTime": { type: "instant", get: (ev) => ev.endMs },
  createdDateTime: { type: "instant", get: (ev) => ev.createdMs },
  lastModifiedDateTime: { type: "instant", get: (ev) => ev.modifiedMs },
};

export type Comparator = (a: StoredEvent, b: StoredEvent) => number;

const ORDERABLE: Record<string, (ev: StoredEvent) => string | number> = {
  "start/dateTime": (ev) => ev.startMs,
  "end/dateTime": (ev) => ev.endMs,
  createdDateTime: (ev) => ev.createdMs,
  lastModifiedDateTime: (ev) => ev.modifiedMs,
  subject: (ev) => ev.subject.toLowerCase(),
};

/** `$orderby` as a comparator, or null when absent. */
export function parseOrderBy(raw: string | null): Comparator | null {
  if (raw === null || raw.trim() === "") return null;
  const keys = raw.split(",").map((part) => {
    const [path, dir, ...rest] = part.trim().split(/\s+/);
    const get = path === undefined ? undefined : ORDERABLE[path];
    if (!get || rest.length > 0 || (dir !== undefined && !/^(asc|desc)$/i.test(dir))) throw unmodelled("$orderby", `$orderby=${raw}`);
    return { get, sign: dir?.toLowerCase() === "desc" ? -1 : 1 };
  });
  return (a, b) => {
    for (const k of keys) {
      const x = k.get(a);
      const y = k.get(b);
      if (x !== y) return (x < y ? -1 : 1) * k.sign;
    }
    return 0;
  };
}

type Token = { kind: "lparen" | "rparen" } | { kind: "string"; value: string } | { kind: "word"; value: string };

function malformed(raw: string): GraphInputError {
  return new GraphInputError("BadRequest", `Invalid filter clause: ${raw}`);
}

function tokenize(raw: string): Token[] {
  const out: Token[] = [];
  let i = 0;
  while (i < raw.length) {
    const ch = raw[i]!;
    if (/\s/.test(ch)) {
      i++;
    } else if (ch === "(") {
      out.push({ kind: "lparen" });
      i++;
    } else if (ch === ")") {
      out.push({ kind: "rparen" });
      i++;
    } else if (ch === ",") {
      out.push({ kind: "word", value: "," });
      i++;
    } else if (ch === "'") {
      let value = "";
      i++;
      for (;;) {
        if (i >= raw.length) throw malformed(raw);
        if (raw[i] === "'") {
          if (raw[i + 1] === "'") {
            value += "'";
            i += 2;
            continue;
          }
          i++;
          break;
        }
        value += raw[i];
        i++;
      }
      out.push({ kind: "string", value });
    } else {
      const m = /^[A-Za-z0-9_/.:+-]+/.exec(raw.slice(i));
      if (!m) throw malformed(raw);
      out.push({ kind: "word", value: m[0] });
      i += m[0].length;
    }
  }
  return out;
}

export type Predicate = (ev: StoredEvent) => boolean;

const OPS = ["eq", "ne", "gt", "ge", "lt", "le"] as const;

/** `$filter` as a predicate, or null when absent. */
export function parseFilter(raw: string | null): Predicate | null {
  if (raw === null || raw.trim() === "") return null;
  const tokens = tokenize(raw);
  let pos = 0;
  const peekWord = (): string | null => {
    const t = tokens[pos];
    return t?.kind === "word" ? t.value.toLowerCase() : null;
  };

  const comparison = (): Predicate => {
    const left = tokens[pos++];
    if (left?.kind !== "word") throw malformed(raw);
    if (tokens[pos]?.kind === "lparen") throw unmodelled("$filter", `$filter function ${left.value}(…)`);
    const field = FIELDS[left.value];
    if (!field) throw unmodelled("$filter", `$filter on ${left.value}`);
    const opTok = tokens[pos++];
    const op = opTok?.kind === "word" ? opTok.value.toLowerCase() : "";
    if (!(OPS as readonly string[]).includes(op)) throw malformed(raw);
    const litTok = tokens[pos++];
    if (litTok === undefined || !("value" in litTok)) throw malformed(raw);
    const lit = litTok;
    let value: Value;
    if (field.type === "instant") {
      const ms = parseGraphDateTime(lit.value);
      if (Number.isNaN(ms)) throw malformed(raw);
      value = ms;
    } else if (lit.kind === "string") {
      if (field.type !== "string") throw malformed(raw);
      value = lit.value;
    } else if (/^(true|false)$/i.test(lit.value) && field.type === "boolean") {
      value = lit.value.toLowerCase() === "true";
    } else if (/^null$/i.test(lit.value)) {
      value = null;
    } else {
      throw malformed(raw);
    }
    if (field.type !== "instant" && op !== "eq" && op !== "ne") throw unmodelled("$filter", `$filter ${op} on ${left.value}`);
    const norm = (v: Value) => (typeof v === "string" ? v.toLowerCase() : v);
    return (ev) => {
      const got = field.get(ev);
      const values = Array.isArray(got) ? got : [got];
      const match = (v: Value): boolean => {
        if (op === "eq") return norm(v) === norm(value);
        if (op === "ne") return norm(v) !== norm(value);
        if (typeof v !== "number" || typeof value !== "number") return false;
        return op === "gt" ? v > value : op === "ge" ? v >= value : op === "lt" ? v < value : v <= value;
      };
      return op === "ne" ? values.every(match) : values.some(match);
    };
  };

  const unary = (): Predicate => {
    if (peekWord() === "not") throw unmodelled("$filter", "$filter not");
    if (tokens[pos]?.kind === "lparen") {
      pos++;
      const inner = or();
      if (tokens[pos++]?.kind !== "rparen") throw malformed(raw);
      return inner;
    }
    return comparison();
  };

  const and = (): Predicate => {
    let p = unary();
    while (peekWord() === "and") {
      pos++;
      const left = p;
      const right = unary();
      p = (ev) => left(ev) && right(ev);
    }
    return p;
  };

  const or = (): Predicate => {
    let p = and();
    while (peekWord() === "or") {
      pos++;
      const left = p;
      const right = and();
      p = (ev) => left(ev) || right(ev);
    }
    return p;
  };

  const p = or();
  if (pos !== tokens.length) throw malformed(raw);
  return p;
}

/** A non-negative integer query option (`$top`, `$skip`), or null when absent. */
export function parseCount(raw: string | null, name: string): number | null {
  if (raw === null) return null;
  if (!/^\d+$/.test(raw.trim())) throw new GraphInputError("BadRequest", `Invalid value '${raw}' for query option '${name}'.`);
  return Number(raw.trim());
}
