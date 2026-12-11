/**
 * A per-collection change log: the provider-neutral half of incremental
 * sync. A collection is whatever a provider syncs over (a Google calendar's
 * events, a Graph mailbox's calendar view); each has its own monotonic
 * change sequence. A module records every create, update and delete, and
 * the log answers "what changed since this token".
 *
 * Both providers' sync protocols sit on top:
 * - Google `events.list`: a full list hands out `nextSyncToken` on its last
 *   page; `syncToken` asks for changes since; a token the log can't serve is
 *   `410 Gone` (`fullSyncRequired`). Deletions come back as cancelled items.
 * - Graph `calendarView/delta`: `@odata.nextLink` (`$skiptoken`) pages,
 *   `@odata.deltaLink` (`$deltatoken`) ends a round; deletions, and items
 *   that left the round's window, come back as `@removed`.
 * `sync()` does the shared part (full or incremental, paged, sync point
 * pinned at the first page, deletions and out-of-scope items as `removed`);
 * the module maps tokens to its parameters and formats the entries.
 *
 * Tokens are self-contained (see tokens.ts) and carry an optional context:
 * the query a round was started with (a time window, filters), which the
 * token hands back so the module needn't store it. The log lives in a state
 * slot of the module that creates it, so snapshots keep tokens valid.
 *
 * Every change extends a hash chain over the collection's history (id,
 * kind, virtual time, the previous link), and a token carries the link at
 * its sequence. A token is served only when the log's history up to that
 * sequence is the one the token saw, so a token from before a reset, from
 * another snapshot, or from before an `invalidate`, is refused rather than
 * answered with a wrong delta, even once the new log has reached its
 * sequence. Reading an untouched collection changes nothing in the store.
 */

import type { ModuleContext } from "../core/module.ts";
import type { Json } from "../core/store.ts";
import { decodeToken, encodeToken } from "./tokens.ts";

export type ChangeKind = "create" | "update" | "delete";

export interface Change {
  /** Position in the collection's sequence, from 1. */
  seq: number;
  id: string;
  kind: ChangeKind;
  /** Virtual time of the change, epoch ms. */
  atMs: number;
}

/** A change as `changesSince` reports it: the latest one per id. */
export interface ReportedChange extends Change {
  /** The id's first change in the range was its creation. */
  created: boolean;
}

/**
 * Why a sync or page token can't be served. A module answers all of these
 * as its provider does for a stale token (Google 410 `fullSyncRequired`,
 * Graph 410 `syncStateNotFound`), unless it models a reason differently.
 * - `malformed`: not a token of this kind.
 * - `foreign`: minted by another log or for another collection.
 * - `invalidated`: the log's history no longer matches the one the token
 *   saw (an `invalidate`, a reset, another snapshot), or the token is ahead
 *   of the log.
 * - `expired`: older than the oldest change the log retains.
 */
export type SyncTokenReason = "malformed" | "foreign" | "invalidated" | "expired";

export class SyncTokenError extends Error {
  readonly reason: SyncTokenReason;

  constructor(reason: SyncTokenReason, message: string) {
    super(message);
    this.name = "SyncTokenError";
    this.reason = reason;
  }
}

/** A page token that isn't one of this log's (a module's 400). */
export class PageTokenError extends Error {
  constructor(message: string) {
    super(message);
    this.name = "PageTokenError";
  }
}

export interface ChangeLogOptions {
  /**
   * Changes kept per collection. Older ones are dropped, and tokens older
   * than the oldest kept change become `expired`. Default: keep everything.
   */
  retain?: number;
}

export type SortKey = string | number;

export interface SyncRequest<T> {
  collection: string;
  /** Changes since this token. Absent or null: a full sync. */
  syncToken?: string | null;
  /** Continues a paged round; when given, it alone decides the round. */
  pageToken?: string | null;
  pageSize: number;
  /** The query to carry in this round's tokens. A token's own context wins. */
  context?: Json;
  /** Full sync: every current item in scope of `context`, in any order. */
  list: (context: Json | null) => T[];
  /** Incremental: the current item, or undefined when gone or out of scope. */
  get: (id: string, context: Json | null) => T | undefined;
  id: (item: T) => string;
  /**
   * Full-sync page order: by this key, then by id (default: by id alone).
   * Pages continue after the previous page's last (key, id), so an item
   * deleted, added or moved between pages never makes an unchanged one
   * skip; the change itself comes in the next incremental round.
   */
  sortKey?: (item: T) => SortKey;
}

export type SyncEntry<T> =
  | { kind: "item"; id: string; item: T; change: ReportedChange | null }
  | { kind: "removed"; id: string; change: ReportedChange };

export interface SyncResult<T> {
  entries: SyncEntry<T>[];
  /** Set on every page but the last. */
  nextPageToken: string | null;
  /** Set on the last page only. */
  nextSyncToken: string | null;
  /** The round's context (from its token, else the request). */
  context: Json | null;
  /** A full sync (no sync token), rather than an incremental one. */
  full: boolean;
}

export interface ChangeLog {
  /** The log's name in tokens and dumps, `<module>.<name>`. */
  readonly name: string;
  record(collection: string, id: string, kind: ChangeKind): Change;
  /** The collection's latest sequence number, 0 before any change. */
  lastSeq(collection: string): number;
  /** A sync token for "now", carrying `context`. */
  token(collection: string, context?: Json): string;
  /** Changes after `token`, latest per id, in change order. Throws `SyncTokenError`. */
  changesSince(collection: string, token: string): { changes: ReportedChange[]; seq: number; context: Json | null };
  /** Makes every outstanding token for the collection `invalidated`. */
  invalidate(collection: string): void;
  /** Hears every recorded change (for scheduling notifications). Not persisted. */
  onRecord(listener: (collection: string, change: Change) => void): void;
  /** One page of a full or incremental sync round. */
  sync<T>(request: SyncRequest<T>): SyncResult<T>;
}

interface StoredChange extends Change {
  /** The history's hash chain link after this change. */
  h: string;
}

interface CollectionState {
  seq: number;
  /** Changes with seq <= floor were dropped (retain, invalidate). */
  floor: number;
  /** The chain link at `floor`. */
  floorHash: string;
  entries: StoredChange[];
}

interface LogState {
  collections: Record<string, CollectionState>;
}

/** A point in a collection's history: a sequence number and its chain link. */
type Point = {
  s: number;
  h: string;
};

type Cursor = {
  k: SortKey;
  i: string;
};

interface SyncPayload {
  k: "sync";
  l: string;
  c: string;
  s: number;
  h: string;
  x: Json | null;
}

interface PagePayload {
  k: "page";
  l: string;
  c: string;
  /** The round's sync point. */
  s: number;
  h: string;
  /** Incremental rounds: changes after this point. Full rounds: null. */
  f: Point | null;
  /** Full rounds: the previous page's last (key, id). */
  a: Cursor | null;
  /** Incremental rounds: offset of the next page. */
  o: number;
  x: Json | null;
}

const KINDS: readonly ChangeKind[] = ["create", "update", "delete"];

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function isSeq(v: unknown): v is number {
  return typeof v === "number" && Number.isInteger(v) && v >= 0;
}

function isPoint(v: unknown): v is Point {
  return isObj(v) && isSeq(v.s) && typeof v.h === "string";
}

function isSortKey(v: unknown): v is SortKey {
  return typeof v === "string" || (typeof v === "number" && Number.isFinite(v));
}

/** cyrb53: a 53-bit non-cryptographic string hash, as 14 hex digits. */
function hash(text: string): string {
  let h1 = 0xdeadbeef;
  let h2 = 0x41c6ce57;
  for (let i = 0; i < text.length; i++) {
    const ch = text.charCodeAt(i);
    h1 = Math.imul(h1 ^ ch, 2654435761);
    h2 = Math.imul(h2 ^ ch, 1597334677);
  }
  h1 = Math.imul(h1 ^ (h1 >>> 16), 2246822507) ^ Math.imul(h2 ^ (h2 >>> 13), 3266489909);
  h2 = Math.imul(h2 ^ (h2 >>> 16), 2246822507) ^ Math.imul(h1 ^ (h1 >>> 13), 3266489909);
  return (4294967296 * (2097151 & h2) + (h1 >>> 0)).toString(16).padStart(14, "0");
}

function compareKeys(a: SortKey, b: SortKey): number {
  if (typeof a === typeof b) return a < b ? -1 : a > b ? 1 : 0;
  return typeof a === "number" ? -1 : 1;
}

export function createChangeLog(ctx: ModuleContext, name: string, options: ChangeLogOptions = {}): ChangeLog {
  const logName = `${ctx.module}.${name}`;
  const retain = options.retain;
  if (retain !== undefined && (!Number.isInteger(retain) || retain < 1)) {
    throw new Error(`change log ${logName}: retain must be a positive integer`);
  }
  const slot = ctx.state<LogState>(name, { init: () => ({ collections: {} }) });
  const listeners: ((collection: string, change: Change) => void)[] = [];

  /** An untouched collection, never stored: reads of it leave the store alone. */
  const empty = (collection: string): CollectionState => ({
    seq: 0,
    floor: 0,
    floorHash: hash(`${logName}\u0000${collection}`),
    entries: [],
  });

  const peek = (collection: string): CollectionState => slot.get().collections[collection] ?? empty(collection);

  const stored = (collection: string): CollectionState => {
    const all = slot.get().collections;
    return (all[collection] ??= empty(collection));
  };

  /** The chain link at `seq`, which must be within [floor, seq]. */
  const linkAt = (c: CollectionState, seq: number): string => (seq === c.floor ? c.floorHash : c.entries[seq - c.floor - 1]!.h);

  /** Throws unless the log's history passes through `p`. */
  const verify = (c: CollectionState, p: Point): void => {
    if (p.s > c.seq) throw new SyncTokenError("invalidated", "the token is ahead of the log (invalidated or reset since)");
    if (p.s < c.floor) throw new SyncTokenError("expired", "the token is older than the oldest retained change");
    if (linkAt(c, p.s) !== p.h) {
      throw new SyncTokenError("invalidated", "the log's history differs from the token's (invalidated, reset or restored since)");
    }
  };

  const point = (c: CollectionState, seq: number): Point => ({ s: seq, h: linkAt(c, seq) });

  const decodeSync = (collection: string, token: string): SyncPayload => {
    const p = decodeToken(token);
    if (!isObj(p) || p.k !== "sync" || typeof p.l !== "string" || typeof p.c !== "string" || !isSeq(p.s) || typeof p.h !== "string") {
      throw new SyncTokenError("malformed", "not a sync token");
    }
    if (p.l !== logName || p.c !== collection) throw new SyncTokenError("foreign", "the sync token belongs to another collection");
    return { k: "sync", l: p.l, c: p.c, s: p.s, h: p.h, x: (p.x ?? null) as Json | null };
  };

  const decodePage = (collection: string, token: string): PagePayload => {
    const p = decodeToken(token);
    const isCursor = (a: unknown): a is Cursor => isObj(a) && isSortKey(a.k) && typeof a.i === "string";
    if (!isObj(p) || p.k !== "page" || typeof p.l !== "string" || typeof p.c !== "string" || !isSeq(p.s) || typeof p.h !== "string" || !isSeq(p.o)) {
      throw new PageTokenError("not a page token");
    }
    // A full round continues after a cursor; an incremental one at an offset.
    const full = p.f === null && isCursor(p.a) && p.o === 0;
    const incremental = isPoint(p.f) && p.a === null;
    if (!full && !incremental) throw new PageTokenError("not a page token");
    if (p.l !== logName || p.c !== collection) throw new PageTokenError("the page token belongs to another collection");
    return {
      k: "page",
      l: p.l,
      c: p.c,
      s: p.s,
      h: p.h,
      f: p.f as Point | null,
      a: p.a as Cursor | null,
      o: p.o,
      x: (p.x ?? null) as Json | null,
    };
  };

  const syncToken = (collection: string, at: Point, context: Json | null): string =>
    encodeToken({ k: "sync", l: logName, c: collection, s: at.s, h: at.h, x: context });

  /** Latest change per id in (from, to], ordered by that latest change. */
  const between = (c: CollectionState, from: number, to: number): ReportedChange[] => {
    const latest = new Map<string, ReportedChange>();
    for (const { h: _h, ...e } of c.entries) {
      if (e.seq <= from || e.seq > to) continue;
      const prev = latest.get(e.id);
      latest.delete(e.id);
      latest.set(e.id, { ...e, created: prev ? prev.created : e.kind === "create" });
    }
    return [...latest.values()];
  };

  const log: ChangeLog = {
    name: logName,

    record(collection, id, kind) {
      if (!KINDS.includes(kind)) throw new Error(`unknown change kind ${JSON.stringify(kind)}`);
      if (typeof id !== "string" || id === "") throw new Error("a change needs a non-empty id");
      const c = stored(collection);
      const change: Change = { seq: c.seq + 1, id, kind, atMs: ctx.clock.now() };
      const h = hash(`${linkAt(c, c.seq)}\u0000${change.seq}\u0000${id}\u0000${kind}\u0000${change.atMs}`);
      c.seq = change.seq;
      c.entries.push({ ...change, h });
      if (retain !== undefined && c.entries.length > retain) {
        const dropped = c.entries.splice(0, c.entries.length - retain);
        const lastDropped = dropped[dropped.length - 1]!;
        c.floor = lastDropped.seq;
        c.floorHash = lastDropped.h;
      }
      for (const listener of listeners) listener(collection, { ...change });
      return { ...change };
    },

    lastSeq(collection) {
      return peek(collection).seq;
    },

    token(collection, context) {
      const c = peek(collection);
      return syncToken(collection, point(c, c.seq), context ?? null);
    },

    changesSince(collection, token) {
      const p = decodeSync(collection, token);
      const c = peek(collection);
      verify(c, p);
      return { changes: between(c, p.s, c.seq), seq: c.seq, context: p.x };
    },

    invalidate(collection) {
      const c = stored(collection);
      c.floorHash = hash(`${linkAt(c, c.seq)}\u0000invalidated\u0000${c.seq}\u0000${ctx.clock.now()}`);
      c.floor = c.seq;
      c.entries = [];
    },

    onRecord(listener) {
      listeners.push(listener);
    },

    sync<T>(req: SyncRequest<T>): SyncResult<T> {
      if (!Number.isInteger(req.pageSize) || req.pageSize < 1) throw new Error("sync pageSize must be a positive integer");
      const c = peek(req.collection);
      let round: { at: Point; from: Point | null; cursor: Cursor | null; offset: number; context: Json | null };
      if (req.pageToken !== undefined && req.pageToken !== null) {
        const p = decodePage(req.collection, req.pageToken);
        if (p.f !== null) verify(c, p.f);
        verify(c, p);
        round = { at: { s: p.s, h: p.h }, from: p.f, cursor: p.a, offset: p.o, context: p.x };
      } else if (req.syncToken !== undefined && req.syncToken !== null) {
        const p = decodeSync(req.collection, req.syncToken);
        verify(c, p);
        round = { at: point(c, c.seq), from: { s: p.s, h: p.h }, cursor: null, offset: 0, context: p.x };
      } else {
        round = { at: point(c, c.seq), from: null, cursor: null, offset: 0, context: req.context ?? null };
      }

      const page = (extra: { a: Cursor | null; o: number }): string =>
        encodeToken({ k: "page", l: logName, c: req.collection, s: round.at.s, h: round.at.h, f: round.from, a: extra.a, o: extra.o, x: round.context });

      let entries: SyncEntry<T>[];
      let nextPageToken: string | null = null;
      if (round.from === null) {
        const keyOf = req.sortKey ?? ((item: T) => req.id(item));
        const order = (a: { k: SortKey; i: string }, b: { k: SortKey; i: string }) => compareKeys(a.k, b.k) || compareKeys(a.i, b.i);
        const after = round.cursor;
        const rest = req
          .list(round.context)
          .map((item) => ({ item, k: keyOf(item), i: req.id(item) }))
          .filter((x) => after === null || order(x, after) > 0)
          .sort(order);
        const taken = rest.slice(0, req.pageSize);
        entries = taken.map(({ item, i }) => ({ kind: "item", id: i, item, change: null }));
        if (rest.length > req.pageSize) {
          const lastTaken = taken[taken.length - 1]!;
          nextPageToken = page({ a: { k: lastTaken.k, i: lastTaken.i }, o: 0 });
        }
      } else {
        const changes = between(c, round.from.s, round.at.s);
        const end = round.offset + req.pageSize;
        entries = changes.slice(round.offset, end).map((change): SyncEntry<T> => {
          const item = change.kind === "delete" ? undefined : req.get(change.id, round.context);
          return item === undefined ? { kind: "removed", id: change.id, change } : { kind: "item", id: change.id, item, change };
        });
        if (end < changes.length) nextPageToken = page({ a: null, o: end });
      }

      return {
        entries,
        nextPageToken,
        nextSyncToken: nextPageToken === null ? syncToken(req.collection, round.at, round.context) : null,
        context: round.context,
        full: round.from === null,
      };
    },
  };
  return log;
}
