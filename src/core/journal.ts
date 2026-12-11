/**
 * Every data-plane request the fake answers ("inbound"), and every call the
 * fake itself makes through its outbound transport ("outbound": webhook
 * deliveries, validation handshakes), with responses, in completion order.
 * Lets a test assert what a client did ("no calendar read here", "exactly one
 * send"), which live accounts can only infer. Control-plane calls are not
 * journaled, so reading the journal never changes it.
 */

import type { UnimplementedDetail } from "./errors.ts";

export type JournalDirection = "inbound" | "outbound";

export interface JournalRecord {
  /** A request to the fake, or a call the fake made. */
  direction: JournalDirection;
  /** Virtual time the request started, ISO-8601. */
  at: string;
  atMs: number;
  /** Inbound: who called, from the handle context ("unknown" if unsaid). Outbound: the calling module. */
  caller: string;
  method: string;
  url: string;
  host: string;
  path: string;
  /** Inbound: matched module and route name, or null when nothing matched. Outbound: module and its label. */
  module: string | null;
  route: string | null;
  /** HTTP status; 0 for an outbound call whose transport failed. */
  status: number;
  requestHeaders: Record<string, string>;
  requestBody: string | null;
  responseHeaders: Record<string, string>;
  responseBody: string | null;
  /** Set when the fake answered 501 fake_unimplemented. */
  unimplemented: UnimplementedDetail | null;
  /** Set when a handler crashed (the fake answered 500), or an outbound transport failed. */
  error: string | null;
}

export interface JournalEntry extends JournalRecord {
  seq: number;
}

export interface JournalQuery {
  direction?: JournalDirection;
  caller?: string;
  method?: string;
  host?: string;
  path?: string;
  pathPrefix?: string;
  module?: string;
  route?: string;
  status?: number;
  /** Only the 501s (true) or only the rest (false). */
  unimplemented?: boolean;
  /**
   * Only faults (true) or only the rest (false). A fault is a 501
   * fake_unimplemented, a handler crash (500) or an outbound call whose
   * transport failed (status 0); a status a handler chose (a 404, a modelled
   * 503) is not one. Gate a run on `fault=true` being empty.
   */
  fault?: boolean;
  /** Only entries with `seq` greater than this. */
  since?: number;
  /** At most this many, oldest first. */
  limit?: number;
}

export function isFault(entry: JournalRecord): boolean {
  return entry.unimplemented !== null || entry.error !== null;
}

function copy(entry: JournalEntry): JournalEntry {
  return structuredClone(entry);
}

export class Journal {
  #entries: JournalEntry[] = [];
  #seq = 0;

  record(record: JournalRecord): JournalEntry {
    const entry = { seq: ++this.#seq, ...record };
    this.#entries.push(entry);
    return copy(entry);
  }

  /** The highest `seq` handed out so far; use as a `since` cursor. */
  get lastSeq(): number {
    return this.#seq;
  }

  query(q: JournalQuery = {}): JournalEntry[] {
    const method = q.method?.toUpperCase();
    const host = q.host?.toLowerCase();
    const out: JournalEntry[] = [];
    for (const e of this.#entries) {
      if (q.since !== undefined && e.seq <= q.since) continue;
      if (q.direction !== undefined && e.direction !== q.direction) continue;
      if (q.caller !== undefined && e.caller !== q.caller) continue;
      if (method !== undefined && e.method !== method) continue;
      if (host !== undefined && e.host !== host) continue;
      if (q.path !== undefined && e.path !== q.path) continue;
      if (q.pathPrefix !== undefined && !e.path.startsWith(q.pathPrefix)) continue;
      if (q.module !== undefined && e.module !== q.module) continue;
      if (q.route !== undefined && e.route !== q.route) continue;
      if (q.status !== undefined && e.status !== q.status) continue;
      if (q.unimplemented !== undefined && (e.unimplemented !== null) !== q.unimplemented) continue;
      if (q.fault !== undefined && isFault(e) !== q.fault) continue;
      out.push(copy(e));
      if (q.limit !== undefined && out.length >= q.limit) break;
    }
    return out;
  }

  /** Drops every entry; numbering carries on. */
  clear(): void {
    this.#entries = [];
  }
}
