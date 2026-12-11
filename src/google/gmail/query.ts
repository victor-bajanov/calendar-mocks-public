/**
 * Gmail search (`q=`) for the fake: the operators the fake models compile to
 * one predicate over the shared mailbox's messages. Anything else (OR,
 * grouping, size, categories, spam/trash/drafts, `h` periods...) is a
 * `FakeUnimplementedError`, so a run never gets a silently wrong answer.
 *
 * Modelled: bare words and "quoted phrases" (case-insensitive substring of
 * the subject, bodies, addresses and attachment names), `from:` `to:` (any
 * recipient, as Gmail) `cc:` `bcc:` `subject:` `in:sent|inbox|anywhere`
 * `is:unread|read|starred` `label:` `has:attachment` `filename:`
 * `rfc822msgid:` `after:`/`before:` (epoch seconds, or a date taken as
 * midnight Pacific time, as Gmail documents) `newer_than:`/`older_than:`
 * (`d`, `m`, `y`), each optionally negated with a leading `-`. Terms are
 * ANDed. Dates compare against the message's internal date (when it reached
 * the mailbox): `after:` inclusive, `before:` exclusive.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import type { MailAddress, MailMessage } from "../../shared/mailbox.ts";

export interface QueryTerm {
  negated: boolean;
  /** Lowercased operator, or null for a bare word or phrase. */
  operator: string | null;
  value: string;
}

const unsupported = (what: string): FakeUnimplementedError =>
  new FakeUnimplementedError({ kind: "behaviour", parameter: "q", what: `Gmail search ${what}` });

/** Splits a query into terms; quotes keep a phrase together. */
export function parseQuery(q: string): QueryTerm[] {
  const terms: QueryTerm[] = [];
  let i = 0;
  while (i < q.length) {
    if (/\s/.test(q[i]!)) {
      i++;
      continue;
    }
    let token = "";
    while (i < q.length && !/\s/.test(q[i]!)) {
      const c = q[i]!;
      if ("(){}".includes(c)) throw unsupported(`grouping ${JSON.stringify(c)}`);
      if (c === '"') {
        const end = q.indexOf('"', i + 1);
        if (end < 0) throw unsupported("with an unterminated quote");
        token += q.slice(i, end + 1);
        i = end + 1;
        continue;
      }
      token += c;
      i++;
    }
    if (token === "OR" || token === "AND" || token === "|") throw unsupported(`operator ${token}`);
    let negated = false;
    if (token.startsWith("-") && token.length > 1) {
      negated = true;
      token = token.slice(1);
    }
    const m = /^([A-Za-z_]+):(.*)$/.exec(token);
    const unquote = (v: string) => (v.length >= 2 && v.startsWith('"') && v.endsWith('"') ? v.slice(1, -1) : v);
    terms.push(m ? { negated, operator: m[1]!.toLowerCase(), value: unquote(m[2]!) } : { negated, operator: null, value: unquote(token) });
  }
  return terms;
}

type Predicate = (m: MailMessage) => boolean;

const has = (hay: string | null | undefined, needle: string) => (hay ?? "").toLowerCase().includes(needle.toLowerCase());
const addressHas = (list: MailAddress[], needle: string) => list.some((a) => has(a.address, needle) || has(a.name, needle));

/** Epoch ms of local midnight in America/Los_Angeles on y-m-d. */
function pacificMidnight(y: number, mo: number, d: number): number {
  const guess = Date.UTC(y, mo - 1, d, 8);
  const offsetAt = (ms: number) => {
    const parts = new Intl.DateTimeFormat("en-US", {
      timeZone: "America/Los_Angeles",
      hourCycle: "h23",
      year: "numeric",
      month: "2-digit",
      day: "2-digit",
      hour: "2-digit",
      minute: "2-digit",
      second: "2-digit",
    }).formatToParts(new Date(ms));
    const n = (t: string) => Number(parts.find((p) => p.type === t)!.value);
    return Date.UTC(n("year"), n("month") - 1, n("day"), n("hour"), n("minute"), n("second")) - ms;
  };
  return Date.UTC(y, mo - 1, d) - offsetAt(guess);
}

function parseDate(value: string, operator: string): number {
  if (/^\d+$/.test(value) && value.length > 8) return Number(value) * 1000;
  let m = /^(\d{4})[/-](\d{1,2})[/-](\d{1,2})$/.exec(value);
  if (m) return pacificMidnight(Number(m[1]), Number(m[2]), Number(m[3]));
  m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(value);
  if (m) return pacificMidnight(Number(m[3]), Number(m[1]), Number(m[2]));
  throw unsupported(`${operator}:${value}`);
}

function periodStart(value: string, operator: string, nowMs: number): number {
  const m = /^(\d+)([dmy])$/.exec(value);
  if (!m) throw unsupported(`${operator}:${value}`);
  const n = Number(m[1]);
  const d = new Date(nowMs);
  if (m[2] === "d") return nowMs - n * 86_400_000;
  if (m[2] === "m") return Date.UTC(d.getUTCFullYear(), d.getUTCMonth() - n, d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds(), d.getUTCMilliseconds());
  return Date.UTC(d.getUTCFullYear() - n, d.getUTCMonth(), d.getUTCDate(), d.getUTCHours(), d.getUTCMinutes(), d.getUTCSeconds(), d.getUTCMilliseconds());
}

function termPredicate(t: QueryTerm, nowMs: number): Predicate {
  const v = t.value;
  switch (t.operator) {
    case null:
      return (m) =>
        [m.subject, m.text, m.html].some((s) => has(s, v)) ||
        addressHas([m.from, ...m.to, ...m.cc], v) ||
        m.attachments.some((a) => has(a.filename, v));
    case "from":
      return (m) => addressHas([m.from], v);
    case "to":
      return (m) => addressHas([...m.to, ...m.cc, ...m.bcc], v);
    case "cc":
      return (m) => addressHas(m.cc, v);
    case "bcc":
      return (m) => addressHas(m.bcc, v);
    case "subject":
      return (m) => has(m.subject, v);
    case "in":
      switch (v.toLowerCase()) {
        case "sent":
          return (m) => m.folders.includes("sent");
        case "inbox":
          return (m) => m.folders.includes("inbox");
        case "anywhere":
          return () => true;
        default:
          throw unsupported(`in:${v}`);
      }
    case "is":
      switch (v.toLowerCase()) {
        case "unread":
          return (m) => !m.read;
        case "read":
          return (m) => m.read;
        case "starred":
          return (m) => m.labels.includes("STARRED");
        default:
          throw unsupported(`is:${v}`);
      }
    case "label":
      return (m) => m.labels.some((l) => l.toLowerCase() === v.toLowerCase()) || (v.toLowerCase() === "inbox" && m.folders.includes("inbox")) || (v.toLowerCase() === "sent" && m.folders.includes("sent"));
    case "has":
      if (v.toLowerCase() !== "attachment") throw unsupported(`has:${v}`);
      return (m) => m.attachments.length > 0;
    case "filename":
      return (m) => m.attachments.some((a) => has(a.filename, v));
    case "rfc822msgid": {
      const id = v.replace(/^<|>$/g, "");
      return (m) => m.messageId.replace(/^<|>$/g, "") === id;
    }
    case "after": {
      const at = parseDate(v, "after");
      return (m) => m.receivedAtMs >= at;
    }
    case "before": {
      const at = parseDate(v, "before");
      return (m) => m.receivedAtMs < at;
    }
    case "newer_than": {
      const at = periodStart(v, "newer_than", nowMs);
      return (m) => m.receivedAtMs > at;
    }
    case "older_than": {
      const at = periodStart(v, "older_than", nowMs);
      return (m) => m.receivedAtMs < at;
    }
    default:
      throw unsupported(`operator ${t.operator}:`);
  }
}

/** One predicate for the whole query (every term must hold). */
export function compileQuery(q: string, nowMs: number): Predicate {
  const preds = parseQuery(q).map((t) => {
    const p = termPredicate(t, nowMs);
    return t.negated ? (m: MailMessage) => !p(m) : p;
  });
  return (m) => preds.every((p) => p(m));
}
