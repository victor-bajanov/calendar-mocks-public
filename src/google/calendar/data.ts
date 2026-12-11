/**
 * The Calendar fake's data, as a shared service (`googleCalendarData(ctx)`)
 * so later modules (push channels, sharing, attendees) can build on it
 * without editing this module: one instance per fake, whatever module asks
 * first.
 *
 * - Calendars: every Google account has a primary calendar, created on first
 *   use, keyed by the owner's `accountRef` (so a rename keeps it) and
 *   addressed by the owner's current address or `primary`. A record with
 *   its own `id` is a secondary calendar (none are created here yet).
 * - Events: per calendar, by id. A deleted event stays as a `cancelled`
 *   tombstone, so `showDeleted`, `get` and incremental sync can show it.
 *   A recurring series is its master; untouched instances are computed
 *   (`resolve`, `singleEvents`), changed ones stored (see recurring.ts).
 * - Changes: every write goes through `put`, which records it in the change
 *   log (collection = calendar key; Google sync tokens) and then tells the
 *   `onChange` listeners (a push-channel module schedules notifications
 *   there).
 * - Access: the owner has `owner`; anyone else has what the `addAccessRule`
 *   rules give (a sharing module adds ACLs there), else nothing.
 * - `calendarList`: per viewer, the calendar keys besides their primary in
 *   their calendar list (a sharing module adds entries).
 */

import type { ModuleContext } from "../../core/module.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { createChangeLog, type ChangeKind, type ChangeLog } from "../../shared/changelog.ts";
import { resolveEvent, singleEvents } from "./recurring.ts";

export const PROVIDER = "google";
export const CALENDAR_DATA = "google.calendar.data";

export type CalendarRole = "freeBusyReader" | "reader" | "writer" | "owner";

const RANK: Record<CalendarRole, number> = { freeBusyReader: 1, reader: 2, writer: 3, owner: 4 };

/** True when `role` is at least `need`. */
export function atLeast(role: CalendarRole | null, need: CalendarRole): boolean {
  return role !== null && RANK[role] >= RANK[need];
}

export interface CalendarRecord {
  /** Internal key: the owner's `accountRef` for a primary calendar. */
  key: string;
  ownerRef: string;
  /** Null for a primary calendar (its id is the owner's address). */
  id: string | null;
  timeZone: string;
  /** Null: the calendar id. */
  summary: string | null;
}

/** A start or end: the instant, plus how it was given. */
export interface StoredTime {
  ms: number;
  /** All-day: the date (`YYYY-MM-DD`). */
  date?: string;
  /** The zone the event names for this time, if any. */
  timeZone?: string;
}

export interface StoredAttendee {
  email: string;
  displayName?: string;
  optional?: boolean;
  responseStatus: "needsAction" | "declined" | "tentative" | "accepted";
  comment?: string;
  additionalGuests?: number;
}

export interface StoredConference {
  requestId: string;
  /** The Meet code, `abc-defg-hij`. */
  code: string;
}

export interface StoredEvent {
  id: string;
  calendarKey: string;
  status: "confirmed" | "tentative" | "cancelled";
  summary?: string;
  description?: string;
  location?: string;
  colorId?: string;
  transparency?: "opaque" | "transparent";
  visibility?: "default" | "public" | "private" | "confidential";
  guestsCanModify?: boolean;
  start: StoredTime;
  end: StoredTime;
  attendees?: StoredAttendee[];
  extendedProperties?: { private?: Record<string, string>; shared?: Record<string, string> };
  conference?: StoredConference;
  /** A series master's recurrence lines (`RRULE`, `EXDATE`), as written. */
  recurrence?: string[];
  /** An instance (exception or cancelled instance): its series master's id. */
  recurringEventId?: string;
  /** An instance: the start the series gave it. */
  originalStart?: StoredTime;
  /** Account refs; the organizer is the calendar's owner. */
  creatorRef: string;
  organizerRef: string;
  iCalUID: string;
  sequence: number;
  createdMs: number;
  updatedMs: number;
  /** The change-log sequence number of the last write (etags, ordering). */
  rev: number;
}

interface DataState {
  calendars: Record<string, CalendarRecord>;
  events: Record<string, Record<string, StoredEvent>>;
  calendarList: Record<string, string[]>;
}

export interface CalendarChange {
  calendarKey: string;
  calendarId: string;
  eventId: string;
  kind: ChangeKind;
  /** The change-log sequence number. */
  seq: number;
  /** The request's `sendUpdates`, or null when it had none (or a seed). */
  sendUpdates: string | null;
  /** Who made the change (account ref), or null for a seed. */
  actorRef: string | null;
}

export type AccessRule = (viewer: Account, calendar: CalendarRecord) => CalendarRole | null | undefined;
export type ChangeListener = (change: CalendarChange) => void;

export interface PutOptions {
  sendUpdates?: string | null;
  actor?: Account | null;
  /** Don't tell listeners now (a seed tells them after it commits, via `emit`). */
  silent?: boolean;
}

export interface GoogleCalendarData {
  readonly changes: ChangeLog;
  /** The account's primary calendar, created on first use. */
  primaryCalendar(account: Account, init?: { timeZone?: string; summary?: string | null }): CalendarRecord;
  calendar(key: string): CalendarRecord | undefined;
  calendars(): CalendarRecord[];
  owner(calendar: CalendarRecord): Account | undefined;
  /** The account an `accountRef` names (undefined once it is gone). */
  account(ref: string): Account | undefined;
  /** The id the API shows: the owner's current address for a primary calendar. */
  calendarId(calendar: CalendarRecord): string;
  /** `primary` (the viewer's), an account address (its primary) or a secondary id; undefined when none. */
  findCalendar(calendarId: string, viewer: Account): CalendarRecord | undefined;
  roleOf(viewer: Account, calendar: CalendarRecord): CalendarRole | null;
  addAccessRule(rule: AccessRule): void;
  /** Calendar keys in the viewer's calendar list besides their primary. */
  listedCalendars(viewer: Account): string[];
  setListedCalendars(viewer: Account, keys: string[]): void;
  /** Every event of the calendar, tombstones included. */
  events(calendar: CalendarRecord): StoredEvent[];
  event(calendar: CalendarRecord, id: string): StoredEvent | undefined;
  /** A stored event, else the computed instance of a recurring series the id names (see recurring.ts). */
  resolve(calendar: CalendarRecord, id: string): StoredEvent | undefined;
  /**
   * Every single event of the calendar for `[fromMs, toMs)`: one-off events
   * and stored instances (any status and time), plus each live series'
   * computed instances in the window. Masters are left out.
   */
  singleEvents(calendar: CalendarRecord, fromMs: number, toMs: number): StoredEvent[];
  /** Stores `event`, records the change and (unless silent) tells listeners. */
  put(calendar: CalendarRecord, event: StoredEvent, kind: ChangeKind, options?: PutOptions): CalendarChange;
  /** Tells listeners about a change `put` kept silent. */
  emit(change: CalendarChange): void;
  onChange(listener: ChangeListener): void;
}

function createData(ctx: ModuleContext): GoogleCalendarData {
  const slot = ctx.state<DataState>("state", { init: () => ({ calendars: {}, events: {}, calendarList: {} }) });
  const changes = createChangeLog(ctx, "changes");
  const rules: AccessRule[] = [];
  const listeners: ChangeListener[] = [];

  const owner = (calendar: CalendarRecord): Account | undefined => ctx.directory.findByRef(calendar.ownerRef);

  const data: GoogleCalendarData = {
    changes,

    primaryCalendar(account, init = {}) {
      const state = slot.get();
      const key = accountRef(account);
      let cal = state.calendars[key];
      if (!cal) {
        cal = { key, ownerRef: key, id: null, timeZone: init.timeZone ?? "UTC", summary: init.summary ?? null };
        state.calendars[key] = cal;
      } else {
        if (init.timeZone !== undefined) cal.timeZone = init.timeZone;
        if (init.summary !== undefined) cal.summary = init.summary;
      }
      return cal;
    },

    calendar(key) {
      return Object.hasOwn(slot.get().calendars, key) ? slot.get().calendars[key] : undefined;
    },

    calendars() {
      return Object.values(slot.get().calendars);
    },

    owner,

    account(ref) {
      return ctx.directory.findByRef(ref);
    },

    calendarId(calendar) {
      return calendar.id ?? owner(calendar)?.address ?? calendar.key;
    },

    findCalendar(calendarId, viewer) {
      if (calendarId === "primary") return data.primaryCalendar(viewer);
      const account = ctx.directory.findAccount(PROVIDER, calendarId);
      if (account) return data.primaryCalendar(account);
      return Object.values(slot.get().calendars).find((c) => c.id === calendarId);
    },

    roleOf(viewer, calendar) {
      if (calendar.ownerRef === accountRef(viewer)) return "owner";
      let best: CalendarRole | null = null;
      for (const rule of rules) {
        const role = rule(viewer, calendar) ?? null;
        if (role !== null && !atLeast(best, role)) best = role;
      }
      return best;
    },

    addAccessRule(rule) {
      rules.push(rule);
    },

    listedCalendars(viewer) {
      return [...(slot.get().calendarList[accountRef(viewer)] ?? [])];
    },

    setListedCalendars(viewer, keys) {
      slot.get().calendarList[accountRef(viewer)] = [...keys];
    },

    events(calendar) {
      return Object.values(slot.get().events[calendar.key] ?? {});
    },

    event(calendar, id) {
      const events = slot.get().events[calendar.key];
      return events && Object.hasOwn(events, id) ? events[id] : undefined;
    },

    resolve(calendar, id) {
      return resolveEvent((eventId) => data.event(calendar, eventId), calendar, id);
    },

    singleEvents(calendar, fromMs, toMs) {
      return singleEvents(data.events(calendar), calendar, fromMs, toMs);
    },

    put(calendar, event, kind, options = {}) {
      const state = slot.get();
      (state.events[calendar.key] ??= {})[event.id] = event;
      const recorded = changes.record(calendar.key, event.id, kind);
      event.rev = recorded.seq;
      const change: CalendarChange = {
        calendarKey: calendar.key,
        calendarId: data.calendarId(calendar),
        eventId: event.id,
        kind,
        seq: recorded.seq,
        sendUpdates: options.sendUpdates ?? null,
        actorRef: options.actor ? accountRef(options.actor) : null,
      };
      if (!options.silent) data.emit(change);
      return change;
    },

    emit(change) {
      for (const listener of listeners) listener({ ...change });
    },

    onChange(listener) {
      listeners.push(listener);
    },
  };
  return data;
}

/** The fake's one Calendar data service (created on first request). */
export function googleCalendarData(ctx: Pick<ModuleContext, "shared">): GoogleCalendarData {
  return ctx.shared(CALENDAR_DATA, createData);
}

