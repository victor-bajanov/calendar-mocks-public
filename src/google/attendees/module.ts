/**
 * Google Calendar attendees: the meeting an organiser's event becomes once
 * it lists guests. Mount it after `google.oauth` and `google.calendar`
 * (and `google.channels`, `google.sharing` if used, in any order); it builds
 * on the Calendar module's shared data without changing that module:
 *
 * - A change listener (`googleCalendarData(ctx).onChange`) keeps a copy of
 *   the organiser's event on each guest's primary calendar, for every guest
 *   that is a Google account of this fake, with the same id and iCalUID (as
 *   Google does). Every organiser field is mirrored; each copy keeps its own
 *   colour, transparency and private extended properties. A removed guest's
 *   copy, and every copy of a deleted event, is cancelled.
 * - A guest answers by writing their copy's `attendees[self]` (status,
 *   comment, additional guests); the answer is copied onto the organiser's
 *   event and every other copy. Deleting their copy is declining, and the
 *   copy stays gone until the organiser drops and re-invites them. A guest's
 *   answer belongs to them: an organiser's write carrying a stale status for
 *   a known guest keeps the guest's own.
 * - A time change (start or end) resets every guest's answer to
 *   `needsAction` (quirk `rsvp_kept_on_time_change` keeps them).
 * - A recurring series is copied whole; the organiser's change to one
 *   instance (or its cancellation) reaches each guest's copy under the
 *   instance id, and a guest's write to (or delete of) one computed
 *   instance is a 501.
 * - An interceptor on the Calendar module's `events.patch`/`events.update`
 *   refuses a guest's change to any organiser field (Google's
 *   `403 forbiddenForNonOrganizer` when `guestsCanModify` is false; a 501
 *   when it's true, since edits by guests aren't modelled).
 * - `sendUpdates` (`all`, `externalOnly`: guests without a Google account
 *   of this fake, `none` or absent: nobody) decides the invitation, update,
 *   cancellation and reply emails Google would send; they are recorded, one
 *   per recipient, in the `google.attendees` outbox (`GET /__fake/outbox`),
 *   never sent.
 *
 * Every copy write goes through `put`, so it lands in that calendar's change
 * log (sync tokens) and reaches its push channels. `put` tells listeners
 * synchronously, and this module's own writes come back to its listener:
 * a guard ignores them, so one change writes each calendar at most once.
 */

import { FakeUnimplementedError } from "../../core/errors.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { quirks } from "../../shared/quirks.ts";
import {
  atLeast,
  googleCalendarData,
  PROVIDER,
  type CalendarChange,
  type CalendarRecord,
  type GoogleCalendarData,
  type PutOptions,
  type StoredAttendee,
  type StoredEvent,
} from "../calendar/data.ts";
import { parseInstanceId, resolveEvent } from "../calendar/recurring.ts";
import { editable, eventFields } from "../calendar/resource.ts";
import { apiError } from "../calendar/wire.ts";
import { googleBearer, type GoogleBearerIdentity } from "../oauth/bearer.ts";
import { answerOf, buildCopy, mirrorKey, organiserView, sameAnswer, withAnswer, type Answer } from "./meetings.ts";

export const NOTIFICATIONS_OUTBOX = "google.attendees";
export const RSVP_KEPT_QUIRK = "rsvp_kept_on_time_change";
/** The Calendar module whose writes this module guards. */
const CALENDAR_MODULE = "google.calendar";
const HOST = "www.googleapis.com";

const S = "https://www.googleapis.com/auth/";
// The Calendar module's write scopes, for telling whether its handler will serve a request.
const WRITE_SCOPES = [`${S}calendar`, `${S}calendar.events`, `${S}calendar.events.owned`];

const forbiddenForNonOrganizer = () =>
  apiError(403, "forbiddenForNonOrganizer", "Shared properties can only be changed by the organizer of the event.", {}, "calendar");

export type NotificationKind = "invitation" | "update" | "cancellation" | "reply";
const METHOD: Record<NotificationKind, string> = { invitation: "REQUEST", update: "REQUEST", cancellation: "CANCEL", reply: "REPLY" };

/** One email Google would send about a meeting, to one recipient. */
export interface AttendeeNotification {
  id: string;
  /** When it would be sent (fake clock), ISO-8601. */
  at: string;
  kind: NotificationKind;
  /** The iCalendar method the email's invitation would carry. */
  method: string;
  from: string;
  to: string;
  organizer: string;
  /** The organiser's calendar. */
  calendarId: string;
  eventId: string;
  iCalUID: string;
  summary?: string;
  start: string;
  end: string;
  sequence: number;
  sendUpdates: string;
  /** A reply's answer. */
  responseStatus?: string;
}

interface CopyRecord {
  /** The guest's address as the organiser listed it. */
  email: string;
  calendarKey: string;
  /** The guest deleted their copy (declined); it isn't mirrored until they are re-invited. */
  declined?: boolean;
}

interface MeetingRecord {
  startMs: number;
  endMs: number;
  /** `organiserView` at the last write, for telling an update guests hear about. */
  view: string;
  /** The attendees as last stored, answers included. */
  attendees: StoredAttendee[];
  copies: CopyRecord[];
}

interface AttendeesState {
  /** Organiser calendar key, then event id. */
  meetings: Record<string, Record<string, MeetingRecord>>;
  /** Copy calendar key, then event id, to the organiser's calendar key. */
  copies: Record<string, Record<string, string>>;
  notifications: AttendeeNotification[];
  sent: number;
}

interface Found {
  organiser: CalendarRecord;
  rec: MeetingRecord;
  copy: CopyRecord;
}

const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v)) as T;

export const googleAttendees = defineModule({
  name: "google.attendees",
  setup(ctx) {
    const data = googleCalendarData(ctx);
    const bearer = googleBearer(ctx);
    const q = quirks(ctx);
    q.define({
      name: RSVP_KEPT_QUIRK,
      description: "an organiser's time change keeps every guest's answer instead of resetting it to needsAction",
      cites:
        "The reset follows Google Calendar asking guests to respond again after a time change; the API reference " +
        "doesn't document it, so this switch tests a client against the opposite until a recording pins it",
    });
    const slot = ctx.state<AttendeesState>("state", { init: () => ({ meetings: {}, copies: {}, notifications: [], sent: 0 }) });
    ctx.outbox(NOTIFICATIONS_OUTBOX, () => clone(slot.get().notifications));

    const known = (email: string): Account | undefined => ctx.directory.findAccount(PROVIDER, email);

    /** The meeting `eventId` on `copyCalendar` is a guest's copy of, if it is one. */
    const meetingOf = (copyCalendar: CalendarRecord, eventId: string): Found | undefined => {
      const st = slot.get();
      const key = st.copies[copyCalendar.key]?.[eventId];
      if (key === undefined) return undefined;
      const organiser = data.calendar(key);
      const rec = st.meetings[key]?.[eventId];
      const copy = rec?.copies.find((c) => c.calendarKey === copyCalendar.key);
      return organiser && rec && copy ? { organiser, rec, copy } : undefined;
    };

    let propagating = false;
    data.onChange((change) => {
      // This module's own writes come back here synchronously; they are part of the change being propagated.
      if (propagating) return;
      const calendar = data.calendar(change.calendarKey);
      const event = calendar && data.event(calendar, change.eventId);
      if (!calendar || !event) return;
      propagating = true;
      try {
        const w = writer(ctx, data, slot.get(), known, change);
        if (event.organizerRef === calendar.ownerRef) {
          const keep = q.check(RSVP_KEPT_QUIRK, { account: w.opts.actor ?? null }) !== undefined;
          w.organiserChanged(calendar, event, keep);
        } else {
          const found = meetingOf(calendar, event.id);
          if (found) w.guestChanged(event, found);
        }
      } finally {
        propagating = false;
      }
    });

    // A deleted organiser's meetings go away as Google's do: each one is
    // cancelled, so every guest's copy is cancelled through its calendar's
    // change log (an incremental sync sees `status: "cancelled"`) before the
    // account's own data is purged.
    ctx.onAccountDelete((account) => {
      const ref = accountRef(account);
      const st = slot.get();
      for (const [key, events] of Object.entries(st.meetings)) {
        const calendar = data.calendar(key);
        if (!calendar || calendar.ownerRef !== ref) continue;
        for (const id of Object.keys(events)) {
          const event = data.event(calendar, id);
          if (event && event.status !== "cancelled") data.put(calendar, { ...event, status: "cancelled", updatedMs: ctx.clock.now() }, "delete");
        }
      }
    });

    registerGuard(ctx, data, (request) => bearer(request, { anyOf: WRITE_SCOPES }), meetingOf);
  },
});

/** The writes one change causes (all synchronous, inside the listener's guard). */
function writer(ctx: ModuleContext, data: GoogleCalendarData, st: AttendeesState, known: (email: string) => Account | undefined, change: CalendarChange) {
  const actor = change.actorRef === null ? null : (data.account(change.actorRef) ?? null);
  const opts: PutOptions = { sendUpdates: change.sendUpdates, actor };
  const now = ctx.clock.now();

  const isCopyOf = (existing: StoredEvent, organiser: StoredEvent): boolean =>
    existing.organizerRef === organiser.organizerRef && existing.iCalUID === organiser.iCalUID;

  const index = (copyKey: string, eventId: string, organiserKey: string | null): void => {
    if (organiserKey !== null) (st.copies[copyKey] ??= {})[eventId] = organiserKey;
    else if (st.copies[copyKey]) delete st.copies[copyKey][eventId];
  };

  /** Brings the copy on `target` up to date with `organiser`, unless it already is. */
  const writeCopy = (target: CalendarRecord, organiser: StoredEvent): void => {
    const existing = data.event(target, organiser.id);
    const live = existing !== undefined && existing.status !== "cancelled";
    if (live && mirrorKey(existing) === mirrorKey(organiser)) return;
    data.put(target, buildCopy(organiser, target.key, existing, now), live ? "update" : "create", opts);
  };

  const cancelCopy = (copy: CopyRecord, organiser: StoredEvent): void => {
    index(copy.calendarKey, organiser.id, null);
    const target = data.calendar(copy.calendarKey);
    const existing = target && data.event(target, organiser.id);
    if (!target || !existing || existing.status === "cancelled" || !isCopyOf(existing, organiser)) return;
    data.put(target, { ...existing, status: "cancelled", updatedMs: now }, "delete", opts);
  };

  const notify = (
    kind: NotificationKind,
    event: StoredEvent,
    organiserCalendar: CalendarRecord,
    from: string,
    to: string,
    extra: Partial<AttendeeNotification> = {},
  ): void => {
    const organizer = data.calendarId(organiserCalendar);
    st.notifications.push({
      id: `n${String(++st.sent).padStart(6, "0")}`,
      at: new Date(now).toISOString(),
      kind,
      method: METHOD[kind],
      from,
      to,
      organizer,
      calendarId: organizer,
      eventId: event.id,
      iCalUID: event.iCalUID,
      ...(event.summary !== undefined ? { summary: event.summary } : {}),
      start: new Date(event.start.ms).toISOString(),
      end: new Date(event.end.ms).toISOString(),
      sequence: event.sequence,
      sendUpdates: change.sendUpdates ?? "none",
      ...extra,
    });
  };

  return {
    opts,

    /** The organiser's event changed (created, updated or deleted). */
    organiserChanged(calendar: CalendarRecord, event: StoredEvent, keepAnswers: boolean): void {
      const meetings = (st.meetings[calendar.key] ??= {});
      const rec = Object.hasOwn(meetings, event.id) ? meetings[event.id] : undefined;
      const isOrganiser = (email: string): boolean => {
        const acct = known(email);
        return acct !== undefined && accountRef(acct) === calendar.ownerRef;
      };
      const mode = change.sendUpdates;
      const eligible = (email: string): boolean => !isOrganiser(email) && (mode === "all" || (mode === "externalOnly" && known(email) === undefined));
      const from = data.calendarId(calendar);
      // One instance of a recurring meeting, written for the first time: the
      // series' meeting stands in for its own (who has a copy, who declined,
      // what guests heard).
      const series =
        !rec && event.recurringEventId !== undefined && Object.hasOwn(meetings, event.recurringEventId) ? meetings[event.recurringEventId] : undefined;
      const seriesMaster = series && data.event(calendar, event.recurringEventId!);

      if (event.status === "cancelled" && !rec && series) {
        for (const copy of series.copies) {
          const target = data.calendar(copy.calendarKey);
          if (!target || copy.declined) continue;
          data.put(target, buildCopy(event, target.key, data.event(target, event.id), now), "delete", opts);
        }
        for (const a of series.attendees) if (eligible(a.email)) notify("cancellation", event, calendar, from, a.email);
        return;
      }
      if (event.status === "cancelled") {
        if (!rec) return;
        for (const copy of rec.copies) cancelCopy(copy, event);
        for (const a of rec.attendees) if (eligible(a.email)) notify("cancellation", event, calendar, from, a.email);
        delete meetings[event.id];
        return;
      }
      if (!rec && (event.attendees ?? []).length === 0) return;

      const prior = rec ?? series;
      // What guests saw of this instance before: its own last write, else the instance the series computed.
      const computed =
        !rec && seriesMaster ? resolveEvent((id) => (id === seriesMaster.id ? seriesMaster : undefined), calendar, event.id) : undefined;
      const priorView = rec ? rec.view : computed ? organiserView(computed) : series?.view;
      const declined = new Set((prior?.copies ?? []).filter((c) => c.declined).map((c) => c.email));
      const originalEnd = seriesMaster && event.originalStart ? event.originalStart.ms + (seriesMaster.end.ms - seriesMaster.start.ms) : undefined;
      const instanceMoved = !rec && originalEnd !== undefined && (event.originalStart!.ms !== event.start.ms || originalEnd !== event.end.ms);
      const timeChanged = ((rec !== undefined && (rec.startMs !== event.start.ms || rec.endMs !== event.end.ms)) || instanceMoved) && !keepAnswers;
      // The guests' answers are theirs: fixed up on the event the organiser just wrote, before anyone reads it.
      if (event.attendees) {
        event.attendees = event.attendees.map((a) => {
          if (isOrganiser(a.email)) return a;
          const prev = prior?.attendees.find((p) => p.email === a.email);
          if (prev && declined.has(a.email)) return withAnswer(a, answerOf(prev));
          if (timeChanged) return withAnswer(a, { responseStatus: "needsAction" });
          if (prev && known(a.email)) return withAnswer(a, answerOf(prev));
          return a;
        });
      }

      const copies: CopyRecord[] = [];
      for (const a of event.attendees ?? []) {
        if (isOrganiser(a.email)) continue;
        const acct = known(a.email);
        if (!acct) continue;
        const target = data.primaryCalendar(acct);
        if (copies.some((c) => c.calendarKey === target.key)) continue;
        const prevCopy = prior?.copies.find((c) => c.calendarKey === target.key);
        const existing = data.event(target, event.id);
        // An event of the guest's own that happens to have this id is left alone.
        if (existing && !prevCopy && !isCopyOf(existing, event)) continue;
        const copy: CopyRecord = { email: a.email, calendarKey: target.key };
        if (prevCopy?.declined) copy.declined = true;
        copies.push(copy);
        index(target.key, event.id, calendar.key);
        if (!copy.declined) writeCopy(target, event);
      }
      for (const copy of rec?.copies ?? []) if (!copies.some((k) => k.calendarKey === copy.calendarKey)) cancelCopy(copy, event);

      const view = organiserView(event);
      const before = (prior?.attendees ?? []).map((a) => a.email);
      const after = (event.attendees ?? []).map((a) => a.email);
      for (const email of after) {
        if (!eligible(email)) continue;
        if (!before.includes(email)) notify("invitation", event, calendar, from, email);
        else if (view !== priorView) notify("update", event, calendar, from, email);
      }
      for (const email of before) if (!after.includes(email) && eligible(email)) notify("cancellation", event, calendar, from, email);

      if (after.length === 0) delete meetings[event.id];
      else meetings[event.id] = { startMs: event.start.ms, endMs: event.end.ms, view, attendees: clone(event.attendees ?? []), copies };
    },

    /** A guest's copy changed: their answer goes to the organiser and the other guests. */
    guestChanged(event: StoredEvent, { organiser: organiserCalendar, rec, copy }: Found): void {
      const organiser = data.event(organiserCalendar, event.id);
      if (!organiser || organiser.status === "cancelled") return;
      const before = rec.attendees.find((a) => a.email === copy.email);
      let answer: Answer | undefined;
      if (event.status === "cancelled") {
        copy.declined = true;
        answer = { ...(before ? answerOf(before) : {}), responseStatus: "declined" };
      } else {
        const mine = event.attendees?.find((a) => a.email === copy.email);
        answer = mine ? answerOf(mine) : before && answerOf(before);
        // Other guests' answers are theirs: a stale echo of them is replaced on the copy just written.
        if (organiser.attendees) event.attendees = organiser.attendees.map((a) => (a.email === copy.email && answer ? withAnswer(a, answer) : clone(a)));
      }
      if (!answer || !before || sameAnswer(answer, answerOf(before))) return;

      const attendees = (organiser.attendees ?? []).map((a) => (a.email === copy.email ? withAnswer(a, answer) : a));
      const next: StoredEvent = { ...organiser, attendees, updatedMs: now };
      data.put(organiserCalendar, next, "update", opts);
      rec.attendees = clone(attendees);
      for (const other of rec.copies) {
        if (other === copy || other.declined) continue;
        const target = data.calendar(other.calendarKey);
        if (target) writeCopy(target, next);
      }
      if (change.sendUpdates === "all") {
        notify("reply", next, organiserCalendar, copy.email, data.calendarId(organiserCalendar), { responseStatus: answer.responseStatus });
      }
    },
  };
}

/**
 * Refuses a guest's change to an organiser field on their copy, before the
 * Calendar module stores it. Anything that module would refuse anyway (no
 * token, no access, a malformed body) goes through to it untouched, so its
 * errors keep their order.
 */
function registerGuard(
  ctx: ModuleContext,
  data: GoogleCalendarData,
  authed: (request: Request) => GoogleBearerIdentity,
  meetingOf: (copyCalendar: CalendarRecord, eventId: string) => Found | undefined,
): void {
  const check = async (rctx: RouteContext): Promise<void> => {
    let who: GoogleBearerIdentity;
    try {
      who = authed(rctx.request);
    } catch {
      return;
    }
    const calendar = data.findCalendar(rctx.params.calendarId!, who.account);
    if (!calendar || !atLeast(data.roleOf(who.account, calendar), "writer")) return;
    const existing = data.event(calendar, rctx.params.eventId!);
    const instance = existing ? null : parseInstanceId(rctx.params.eventId!);
    if (instance && meetingOf(calendar, instance.masterId)) {
      throw new FakeUnimplementedError({ kind: "behaviour", what: `a guest's write to one instance of a recurring meeting on ${rctx.request.method} ${HOST}${rctx.url.pathname}` });
    }
    // A delete of anything else is the guest's (declining, for a copy): guestChanged hears it.
    if (rctx.route === "events.delete") return;
    if (!existing || existing.status === "cancelled" || !meetingOf(calendar, existing.id)) return;
    let body: unknown;
    try {
      const text = await rctx.request.clone().text();
      body = text.trim() === "" ? {} : (JSON.parse(text) as unknown);
    } catch {
      return;
    }
    const mode = rctx.route === "events.patch" ? "patch" : "update";
    const where = `${rctx.request.method} ${HOST}${rctx.url.pathname}`;
    let changed: boolean;
    try {
      // conferenceDataVersion 0, so parsing never mints a Meet; conference data is compared below.
      const fields = eventFields(body, { mode, where, calendar, conferenceDataVersion: 0, existing, ids: ctx.ids }, data);
      changed = organiserView(fields) !== organiserView(existing);
    } catch {
      return;
    }
    if (!changed && rctx.url.searchParams.get("conferenceDataVersion") === "1") {
      const current = editable(existing, data, calendar).conferenceData;
      const sent = (body as Record<string, unknown>).conferenceData;
      const after = mode === "patch" && sent === undefined ? current : sent;
      changed = JSON.stringify(after ?? null) !== JSON.stringify(current ?? null);
    }
    if (!changed) return;
    if (existing.guestsCanModify === true) {
      throw new FakeUnimplementedError({ kind: "behaviour", what: `a guest's change to an event with guestsCanModify on ${where}` });
    }
    throw forbiddenForNonOrganizer();
  };

  ctx.intercept(async (rctx, next) => {
    if (rctx.module === CALENDAR_MODULE && (rctx.route === "events.patch" || rctx.route === "events.update" || rctx.route === "events.delete")) await check(rctx);
    return next();
  });
}
