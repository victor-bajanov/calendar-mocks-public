/**
 * The Graph calendar store: one shared service per fake
 * (`graphCalendars(ctx)`) holding every mailbox's events, their change log
 * (which backs `calendarView/delta`), the rules that decide who may read or
 * write another mailbox, and write listeners.
 *
 * It is shared, not private to the routes module, so the later Microsoft
 * modules reach the same calendars without importing each other:
 * - subscriptions listen with `onWrite` and notify;
 * - sharing adds an access rule (`addAccessRule`) and reads other
 *   mailboxes for `getSchedule`;
 * - attendees create per-mailbox copies linked by `iCalUId` (`create` with
 *   `iCalUId`, `organizer` and `responseStatus`) from an `onWrite` listener.
 *
 * Mailboxes are keyed by `accountRef` (provider and subject), so renaming
 * an account keeps its calendar. Every event has two ids, a REST id and an
 * immutable id; either addresses it.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import type { ModuleContext } from "../../core/module.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { createChangeLog, type ChangeLog } from "../../shared/changelog.ts";
import { ALPHABETS } from "../../core/ids.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { mailOf } from "../entra/identity.ts";
import { mergeProperties, parseEventFields, type EventFields, type StoredEvent } from "./event.ts";
import { carriesDate, checkSeries, masterUid, UID_DATE_END, occurrenceOn, occurrences, parseOccurrenceId, uidDate, unsupported } from "./recurrence.ts";
import { GraphInputError, IMMUTABLE_ID_PREFIX, NO_RESPONSE_TIME, REST_ID_PREFIX } from "./wire.ts";

/** The shared service's name (its slots are `graph-calendar-store.*`). */
export const STORE_KEY = "graph-calendar-store";

export type AccessNeed = "read" | "write";

/**
 * Grants `principal` access to `owner`'s calendar. The owner always has
 * access to their own; for anyone else, any rule returning true grants it.
 */
export type AccessRule = (request: { principal: Account; owner: Account; need: AccessNeed }) => boolean;

export interface GraphCalendarWrite {
  kind: "create" | "update" | "delete";
  /** The mailbox written. */
  owner: Account;
  before: StoredEvent | null;
  after: StoredEvent | null;
  /** The `origin` the writer passed, so a listener can tell its own writes apart. */
  origin?: string;
}

/**
 * Shapes what `principal` reads of `owner`'s event (private-item masking).
 * Views run on every read route, before `$filter`, and on the event a write
 * route hands back; the owner's own reads go through them too, so a view
 * returns the event unchanged when it has nothing to hide.
 */
export type ReadView = (request: { principal: Account; owner: Account; event: StoredEvent }) => StoredEvent;

export interface CreateOptions extends WriteOptions {
  /** Links a copy to the meeting it belongs to. Default: a new one. */
  iCalUId?: string;
  /** Default: the owner (an organiser's copy). Another address makes `isOrganizer` false. */
  organizer?: { name: string; address: string };
  /** Default: `organizer` on the organiser's copy, `none` on another. */
  responseStatus?: { response: string; time: string };
  /**
   * Runs on the new event before it is stored: sets fields a body can't
   * (an attendee copy's attendee list, its organiser's join URL).
   */
  init?: (event: StoredEvent) => void;
}

export interface WriteOptions {
  /** Don't tell `onWrite` listeners (seeding). */
  silent?: boolean;
  /** Passed to `onWrite` listeners on the write record. */
  origin?: string;
}

export interface GraphCalendars {
  /**
   * Creates an event from a Graph `POST /events` body. A `transactionId`
   * already used by a live event of the mailbox returns that event (no
   * write). Throws `GraphInputError` (Graph's 400) or a 501.
   */
  create(owner: Account, body: unknown, options?: CreateOptions): StoredEvent;
  /** Applies a Graph `PATCH` body; undefined when no such event. */
  update(owner: Account, id: string, body: unknown, options?: WriteOptions): StoredEvent | undefined;
  /**
   * Changes stored fields no request body can set (`responseStatus`,
   * attendees' `status`, `isCancelled`, `showAs` on a response) as one
   * update: a new `changeKey` and `lastModifiedDateTime`, a change-log entry
   * and an `onWrite` call. Undefined when no such event.
   */
  mutate(owner: Account, id: string, change: (event: StoredEvent) => void, options?: WriteOptions): StoredEvent | undefined;
  /** Deletes; the deleted event, or undefined when no such event. */
  remove(owner: Account, id: string, options?: WriteOptions): StoredEvent | undefined;
  /** By either id form; an id naming an occurrence of a series reads that occurrence. */
  get(owner: Account, id: string): StoredEvent | undefined;
  /** Every stored event of the mailbox (series masters and exceptions included, occurrences not), in creation order. */
  list(owner: Account): StoredEvent[];
  /**
   * What a calendar view of `[fromMs, toMs)` holds: single events and
   * exceptions overlapping it, and each series' occurrences in it (cancelled
   * ones and those stored as exceptions left out). Never a master.
   */
  instances(owner: Account, fromMs: number, toMs: number): StoredEvent[];
  /** A master's own occurrences in the window (not its exceptions). */
  occurrencesOf(owner: Account, master: StoredEvent, fromMs: number, toMs: number): StoredEvent[];
  /**
   * The immutable ids of the occurrences master `masterId` had in
   * `[fromMs, toMs)` at any point of the log in `[fromSeq, toSeq]` (what a
   * delta client may hold of the series).
   */
  occurrencesSeen(owner: Account, masterId: string, fromSeq: number, toSeq: number, fromMs: number, toMs: number): Set<string>;
  findByICalUId(owner: Account, iCalUId: string): StoredEvent[];
  /** The REST id of a deleted event, by its immutable id (delta tombstones). */
  deletedRestId(owner: Account, immutableId: string): string | undefined;
  /**
   * Every position the event held at some point of the mailbox's log in
   * `[fromSeq, toSeq]`: the one in effect at `fromSeq` (its latest change at
   * or before it, if it existed) and those its changes in `(fromSeq, toSeq]`
   * gave it. A delta client may have seen any of them.
   */
  positionsBetween(owner: Account, immutableId: string, fromSeq: number, toSeq: number): Position[];
  addAccessRule(rule: AccessRule): void;
  canAccess(principal: Account, owner: Account, need: AccessNeed): boolean;
  addReadView(view: ReadView): void;
  /** The event as `principal` reads it (every read view applied, in order). */
  view(principal: Account, owner: Account, event: StoredEvent): StoredEvent;
  onWrite(listener: (write: GraphCalendarWrite) => void): void;
  /** The change log behind delta; collection = `collection(owner)`. */
  readonly changes: ChangeLog;
  collection(owner: Account): string;
}

/** Where an event was after one of its changes (delta's "was it in the window"). */
export interface Position {
  seq: number;
  startMs: number;
  endMs: number;
  gone: boolean;
  /** A series master: the series as it stood after this change. */
  series?: StoredEvent;
}

interface MailboxState {
  events: StoredEvent[];
  /** immutable id -> REST id of deleted events. */
  deleted: Record<string, string>;
  /** immutable id -> its position after each change, in change order. */
  positions: Record<string, Position[]>;
}

interface StoreState {
  mailboxes: Record<string, MailboxState>;
}

function clone<T>(v: T): T {
  return JSON.parse(JSON.stringify(v)) as T;
}

/** The local date an occurrence or exception was given by its series (its id carries it). */
function occurrenceDate(ev: StoredEvent): string {
  return parseOccurrenceId(ev.immutableId)!.date;
}

const ICAL_PREFIX = "040000008200E00074C5B7101A82E008";

function createService(ctx: ModuleContext): GraphCalendars {
  const slot = ctx.state<StoreState>("events", { init: () => ({ mailboxes: {} }) });
  const changes = createChangeLog(ctx, "changes");
  const rules: AccessRule[] = [];
  const listeners: ((w: GraphCalendarWrite) => void)[] = [];
  const views: ReadView[] = [];

  const assertMailbox = (owner: Account) => {
    if (owner.provider !== MICROSOFT_PROVIDER) throw new Error(`${owner.address} is not a Microsoft account`);
  };
  const mailbox = (owner: Account): MailboxState => {
    assertMailbox(owner);
    const all = slot.get().mailboxes;
    return (all[accountRef(owner)] ??= { events: [], deleted: {}, positions: {} });
  };
  const peek = (owner: Account): MailboxState | undefined => slot.get().mailboxes[accountRef(owner)];
  const find = (owner: Account, id: string): StoredEvent | undefined =>
    peek(owner)?.events.find((e) => e.immutableId === id || e.restId === id);
  /** The live occurrence an id names (not stored), or undefined. */
  const virtual = (owner: Account, id: string): StoredEvent | undefined => {
    const parsed = parseOccurrenceId(id);
    const master = parsed && find(owner, parsed.masterId);
    if (!parsed || !master || master.type !== "seriesMaster") return undefined;
    return occurrenceOn(master, parsed.date);
  };
  /** A stored event, or the occurrence an id names stored as an exception now (no change recorded). */
  const materialise = (owner: Account, id: string): StoredEvent | undefined => {
    const stored = find(owner, id);
    if (stored) return stored;
    const occ = virtual(owner, id);
    if (!occ) return undefined;
    const exception: StoredEvent = { ...occ, type: "exception", changeKey: changeKey() };
    mailbox(owner).events.push(exception);
    return exception;
  };
  /** Stores a validated update (a computed occurrence becomes an exception), records and announces it. */
  const commit = (owner: Account, id: string, before: StoredEvent, next: StoredEvent, options: WriteOptions | undefined): StoredEvent => {
    const ev = materialise(owner, id)!;
    next.changeKey = changeKey();
    next.modifiedMs = ctx.clock.now();
    Object.assign(ev, next);
    track(owner, ev, "update");
    emit({ kind: "update", owner, before, after: ev }, options);
    return clone(ev);
  };
  /** The master of a stored or computed occurrence. */
  const masterOf = (owner: Account, ev: StoredEvent): StoredEvent | undefined =>
    ev.seriesMasterId === undefined ? undefined : find(owner, ev.seriesMasterId);
  const emit = (w: GraphCalendarWrite, options: WriteOptions | undefined) => {
    if (options?.silent) return;
    const tagged = options?.origin === undefined ? w : { ...w, origin: options.origin };
    for (const l of listeners) l({ ...tagged, before: w.before && clone(w.before), after: w.after && clone(w.after) });
  };
  const idBody = () => ctx.ids.token("graph.event", { alphabet: ALPHABETS.base64url, length: 140 });
  const snapshot = (ev: StoredEvent): Pick<Position, "series"> => (ev.type === "seriesMaster" ? { series: clone(ev) } : {});
  const track = (owner: Account, ev: StoredEvent, kind: "create" | "update" | "delete") => {
    const { seq } = changes.record(accountRef(owner), ev.immutableId, kind);
    (mailbox(owner).positions[ev.immutableId] ??= []).push({ seq, startMs: ev.startMs, endMs: ev.endMs, gone: kind === "delete", ...snapshot(ev) });
    return seq;
  };
  /** Notes a master's new state at `seq` without a change of its own (an occurrence was cancelled). */
  const restate = (owner: Account, master: StoredEvent, seq: number) => {
    (mailbox(owner).positions[master.immutableId] ??= []).push({ seq, startMs: master.startMs, endMs: master.endMs, gone: false, ...snapshot(master) });
  };
  /** Applies a body's recurrence to a new or updated event (zones, the series check). */
  const applySeries = (ev: StoredEvent, f: EventFields, where: string) => {
    if (f.recurrence === undefined) {
      if (ev.type === "seriesMaster" && (f.startMs !== undefined || f.timeZone !== undefined)) checkSeries(ev, undefined);
      return;
    }
    if (ev.type === "occurrence" || ev.type === "exception") throw unsupported(`on an occurrence of a series (${where})`);
    // Occurrence iCalUIds carry their date where a Global Object Id keeps it (characters 33-40).
    if (!carriesDate(ev.iCalUId)) throw unsupported(`a series whose iCalUId is shorter than ${UID_DATE_END} characters (${JSON.stringify(ev.iCalUId)})`);
    ev.type = "seriesMaster";
    ev.recurrence = f.recurrence;
    ev.cancelledDates ??= [];
    checkSeries(ev, f.recurrenceZone);
  };
  const changeKey = () => ctx.ids.token("graph.changeKey", { alphabet: ALPHABETS.base64url, length: 28 });
  const checkTimes = (ev: Pick<StoredEvent, "startMs" | "endMs">) => {
    if (ev.endMs < ev.startMs) throw new GraphInputError("ErrorInvalidRequest", "The end time of the event can't be before its start time.");
  };

  const service: GraphCalendars = {
    changes,
    collection: (owner) => accountRef(owner),

    create(owner, body, options = {}) {
      const box = mailbox(owner);
      const f = parseEventFields(body, "POST /events");
      if (f.transactionId !== undefined) {
        const existing = box.events.find((e) => e.transactionId === f.transactionId);
        if (existing) return clone(existing);
      }
      if (f.startMs === undefined || f.endMs === undefined) {
        throw new GraphInputError("ErrorInvalidRequest", "An event needs a start and an end.");
      }
      const now = ctx.clock.now();
      const body64 = idBody();
      // Exchange names the organiser by the mailbox's primary SMTP address, not its UPN.
      const organizer = options.organizer ?? { name: owner.displayName, address: mailOf(owner) };
      const mine = new Set([owner.address, mailOf(owner), ...owner.aliases].map((a) => a.toLowerCase()));
      const isOrganizer = mine.has(organizer.address.toLowerCase());
      const online = f.isOnlineMeeting === true;
      const ev: StoredEvent = {
        immutableId: `${IMMUTABLE_ID_PREFIX}${body64}=`,
        restId: `${REST_ID_PREFIX}${body64}=`,
        changeKey: changeKey(),
        iCalUId: options.iCalUId ?? `${ICAL_PREFIX}${ctx.ids.token("graph.icaluid", { alphabet: ALPHABETS.hex, length: 48 }).toUpperCase()}`,
        createdMs: now,
        modifiedMs: now,
        subject: f.subject ?? "",
        body: f.body ?? { contentType: "text", content: "" },
        startMs: f.startMs,
        endMs: f.endMs,
        isAllDay: f.isAllDay ?? false,
        location: f.location ?? null,
        showAs: f.showAs ?? "busy",
        sensitivity: f.sensitivity ?? "normal",
        categories: f.categories ?? [],
        isCancelled: false,
        isOrganizer,
        organizer: { ...organizer },
        responseStatus: options.responseStatus ?? { response: isOrganizer ? "organizer" : "none", time: NO_RESPONSE_TIME },
        attendees: f.attendees ?? [],
        isOnlineMeeting: online,
        onlineMeetingProvider: online ? (f.onlineMeetingProvider ?? "teamsForBusiness") : "unknown",
        joinUrl: online
          ? `https://teams.microsoft.com/l/meetup-join/19%3ameeting_${ctx.ids.token("graph.meeting", { alphabet: ALPHABETS.alphanumeric, length: 48 })}%40thread.v2/0`
          : null,
        transactionId: f.transactionId ?? null,
        extendedProperties: mergeProperties([], f.extendedProperties ?? []),
        ...(f.timeZone !== undefined ? { timeZone: f.timeZone } : {}),
        ...(f.endTimeZone !== undefined ? { endTimeZone: f.endTimeZone } : {}),
      };
      if (f.recurrence !== undefined) {
        applySeries(ev, f, "POST /events");
        // A master's iCalUId carries no instance date (occurrences' do), in
        // the bytes a Global Object Id keeps it: a given one must reach them.
        if (options.iCalUId === undefined) ev.iCalUId = masterUid(ev.iCalUId);
      }
      options.init?.(ev);
      checkTimes(ev);
      box.events.push(ev);
      track(owner, ev, "create");
      emit({ kind: "create", owner, before: null, after: ev }, options);
      return clone(ev);
    },

    update(owner, id, body, options) {
      const f = parseEventFields(body, "PATCH /events/{id}");
      const target = find(owner, id) ?? virtual(owner, id);
      if (!target) return undefined;
      if (f.recurrence !== undefined && target.type !== undefined && target.type !== "singleInstance" && target.type !== "seriesMaster") {
        throw unsupported("on an occurrence of a series (PATCH /events/{id})");
      }
      const before = clone(target);
      const ev = target;
      const next: StoredEvent = { ...clone(target), ...(target.type === "occurrence" ? { type: "exception" as const } : {}) };
      if (f.subject !== undefined) next.subject = f.subject;
      if (f.body !== undefined) next.body = f.body;
      if (f.startMs !== undefined) {
        next.startMs = f.startMs;
        if (f.timeZone === undefined) delete next.timeZone;
        else next.timeZone = f.timeZone;
      }
      if (f.endMs !== undefined) {
        next.endMs = f.endMs;
        if (f.endTimeZone === undefined) delete next.endTimeZone;
        else next.endTimeZone = f.endTimeZone;
      }
      if (f.isAllDay !== undefined) next.isAllDay = f.isAllDay;
      if (f.location !== undefined) next.location = f.location;
      if (f.showAs !== undefined) next.showAs = f.showAs;
      if (f.sensitivity !== undefined) next.sensitivity = f.sensitivity;
      if (f.categories !== undefined) next.categories = f.categories;
      if (f.attendees !== undefined) {
        // Keep the responses of attendees who stay on the list.
        next.attendees = f.attendees.map((a) => {
          const was = ev.attendees.find((o) => o.emailAddress.address.toLowerCase() === a.emailAddress.address.toLowerCase());
          return was ? { ...a, status: { ...was.status } } : a;
        });
      }
      if (f.isOnlineMeeting !== undefined && f.isOnlineMeeting !== ev.isOnlineMeeting) {
        throw new FakeUnimplementedError({ kind: "behaviour", what: "isOnlineMeeting changed on PATCH /events/{id} (modelled on create only)" });
      }
      if (f.transactionId !== undefined) next.transactionId = f.transactionId;
      if (f.extendedProperties !== undefined) next.extendedProperties = mergeProperties(ev.extendedProperties, f.extendedProperties);
      checkTimes(next);
      if (target.type === "seriesMaster") {
        if (f.recurrenceRemoved) throw unsupported("recurrence: null on a series master (turning a series into a single event)");
        // Exchange re-anchors or drops a series' exceptions and deleted
        // occurrences when the series moves; the fake doesn't model which.
        const shape = (e: StoredEvent, r: StoredEvent["recurrence"]) => JSON.stringify([e.startMs, e.timeZone ?? null, e.isAllDay, r ?? null]);
        const changed = shape(target, target.recurrence) !== shape(next, f.recurrence ?? target.recurrence);
        const stored = (target.cancelledDates ?? []).length > 0 || (peek(owner)?.events ?? []).some((e) => e.seriesMasterId === target.immutableId);
        if (changed && stored) throw unsupported("moving or reshaping a series that has exceptions or deleted occurrences (PATCH /events/{id})");
      }
      applySeries(next, f, "PATCH /events/{id}");
      return commit(owner, id, before, next, options);
    },

    mutate(owner, id, change, options) {
      const target = find(owner, id) ?? virtual(owner, id);
      if (!target) return undefined;
      const before = clone(target);
      const next: StoredEvent = { ...clone(target), ...(target.type === "occurrence" ? { type: "exception" as const } : {}) };
      change(next);
      checkTimes(next);
      return commit(owner, id, before, next, options);
    },

    remove(owner, id, options) {
      const box = peek(owner);
      const at = box?.events.findIndex((e) => e.immutableId === id || e.restId === id) ?? -1;
      const occ = at < 0 ? virtual(owner, id) : undefined;
      if (!box || (at < 0 && !occ)) return undefined;
      const ev = at < 0 ? occ! : box.events.splice(at, 1)[0]!;
      box.deleted[ev.immutableId] = ev.restId;
      const seq = track(owner, ev, "delete");
      // One occurrence (computed, or stored as an exception): the series remembers it is gone.
      const master = masterOf(owner, ev);
      if (master) {
        master.cancelledDates = [...(master.cancelledDates ?? []), occurrenceDate(ev)];
        restate(owner, master, seq);
      }
      // A whole series: its exceptions go with it.
      if (ev.type === "seriesMaster") {
        for (const x of box.events.filter((e) => e.seriesMasterId === ev.immutableId)) {
          box.events.splice(box.events.indexOf(x), 1);
          box.deleted[x.immutableId] = x.restId;
          track(owner, x, "delete");
        }
      }
      emit({ kind: "delete", owner, before: ev, after: null }, options);
      return clone(ev);
    },

    get: (owner, id) => {
      const ev = find(owner, id) ?? virtual(owner, id);
      return ev && clone(ev);
    },
    list: (owner) => clone(peek(owner)?.events ?? []),
    instances(owner, fromMs, toMs) {
      const out: StoredEvent[] = [];
      for (const e of peek(owner)?.events ?? []) {
        if (e.type === "seriesMaster") out.push(...service.occurrencesOf(owner, e, fromMs, toMs));
        else if (e.startMs < toMs && (e.endMs > fromMs || (e.endMs === e.startMs && e.startMs >= fromMs))) out.push(clone(e));
      }
      return out;
    },
    occurrencesOf(owner, master, fromMs, toMs) {
      return occurrences(master, fromMs, toMs).filter((o) => !find(owner, o.immutableId));
    },
    occurrencesSeen(owner, masterId, fromSeq, toSeq, fromMs, toMs) {
      const seen = new Set<string>();
      for (const p of service.positionsBetween(owner, masterId, fromSeq, toSeq)) {
        if (p.gone || !p.series) continue;
        for (const o of occurrences(p.series, fromMs, toMs)) seen.add(o.immutableId);
      }
      return seen;
    },
    findByICalUId: (owner, uid) => {
      const stored = (peek(owner)?.events ?? []).filter((e) => e.iCalUId === uid);
      // An occurrence's iCalUId names its master's and its date.
      const date = uidDate(uid);
      if (stored.length > 0 || date === null) return clone(stored);
      const out: StoredEvent[] = [];
      for (const m of (peek(owner)?.events ?? []).filter((e) => e.type === "seriesMaster" && masterUid(e.iCalUId) === masterUid(uid))) {
        const occ = occurrenceOn(m, date);
        if (occ && !find(owner, occ.immutableId)) out.push(occ);
      }
      return out;
    },
    deletedRestId: (owner, immutableId) => peek(owner)?.deleted[immutableId],
    positionsBetween(owner, immutableId, fromSeq, toSeq) {
      const history = peek(owner)?.positions[immutableId] ?? [];
      let atFrom: Position | undefined;
      const later: Position[] = [];
      for (const p of history) {
        if (p.seq <= fromSeq) atFrom = p;
        else if (p.seq <= toSeq) later.push(p);
      }
      return (atFrom ? [atFrom, ...later] : later).map((p) => ({ ...p }));
    },

    addAccessRule(rule) {
      rules.push(rule);
    },
    canAccess(principal, owner, need) {
      if (accountRef(principal) === accountRef(owner)) return true;
      return rules.some((r) => r({ principal, owner, need }));
    },
    addReadView(view) {
      views.push(view);
    },
    view(principal, owner, event) {
      return views.reduce((ev, v) => v({ principal, owner, event: ev }), clone(event));
    },
    onWrite(listener) {
      listeners.push(listener);
    },
  };
  return service;
}

/** The fake's Graph calendar store (created on first use). */
export function graphCalendars(ctx: ModuleContext): GraphCalendars {
  return ctx.shared(STORE_KEY, createService);
}
