/**
 * Pure helpers for attendee copies: which fields of an event are the
 * organiser's (shared by every copy) and which belong to one copy, how a
 * copy is built from the organiser's event, and the comparisons the module
 * uses to tell a guest's answer from a forbidden edit.
 */

import type { StoredAttendee, StoredEvent } from "../calendar/data.ts";

/** A guest's own part of their attendee entry. */
export type Answer = Pick<StoredAttendee, "responseStatus" | "comment" | "additionalGuests">;

/**
 * Fields each copy keeps for itself, never mirrored after the copy is made:
 * the colour and private extended properties (Google documents private
 * properties as "private to the copy of the event that appears on this
 * calendar"), and transparency (a guest's own "show me as busy/free"),
 * which starts as the organiser's.
 */
export const COPY_LOCAL = ["colorId", "transparency", "extendedProperties.private"] as const;

function clone<T>(v: T): T {
  return v === undefined ? v : (JSON.parse(JSON.stringify(v)) as T);
}

function sorted(map: Record<string, string> | undefined): [string, string][] {
  return Object.entries(map ?? {}).sort(([a], [b]) => (a < b ? -1 : a > b ? 1 : 0));
}

/**
 * The organiser's fields as one comparable value, attendees reduced to who
 * is invited (statuses are the guests'). Two writes with equal views change
 * nothing a guest may not change.
 */
export function organiserView(
  e: Pick<StoredEvent, "status" | "summary" | "description" | "location" | "visibility" | "guestsCanModify" | "start" | "end" | "attendees" | "extendedProperties" | "conference" | "recurrence">,
): string {
  return JSON.stringify([
    e.status,
    e.summary ?? null,
    e.description ?? null,
    e.location ?? null,
    e.visibility ?? "default",
    e.guestsCanModify ?? false,
    e.start.ms,
    e.start.date ?? null,
    e.end.ms,
    e.end.date ?? null,
    (e.attendees ?? []).map((a) => [a.email, a.optional === true]).sort(),
    sorted(e.extendedProperties?.shared),
    e.conference?.requestId ?? null,
    e.recurrence ?? null,
  ]);
}

/** Everything a copy mirrors, statuses included: equal keys mean the copy is current. */
export function mirrorKey(e: StoredEvent): string {
  return JSON.stringify([organiserView(e), e.attendees ?? [], e.start.timeZone ?? null, e.end.timeZone ?? null, e.sequence, e.creatorRef]);
}

export function sameAnswer(a: Answer | undefined, b: Answer | undefined): boolean {
  return a?.responseStatus === b?.responseStatus && a?.comment === b?.comment && a?.additionalGuests === b?.additionalGuests;
}

/** `attendee` with `answer` in place of its own answer. */
export function withAnswer(attendee: StoredAttendee, answer: Answer): StoredAttendee {
  const out: StoredAttendee = { ...attendee, responseStatus: answer.responseStatus };
  delete out.comment;
  delete out.additionalGuests;
  if (answer.comment !== undefined) out.comment = answer.comment;
  if (answer.additionalGuests !== undefined) out.additionalGuests = answer.additionalGuests;
  return out;
}

export function answerOf(a: StoredAttendee): Answer {
  const out: Answer = { responseStatus: a.responseStatus };
  if (a.comment !== undefined) out.comment = a.comment;
  if (a.additionalGuests !== undefined) out.additionalGuests = a.additionalGuests;
  return out;
}

/**
 * The copy of `organiser`'s event for the calendar `calendarKey`: every
 * organiser field mirrored, the copy-local fields kept from `existing` (a
 * live earlier copy), else started as Google starts them.
 */
export function buildCopy(organiser: StoredEvent, calendarKey: string, existing: StoredEvent | undefined, nowMs: number): StoredEvent {
  const live = existing !== undefined && existing.status !== "cancelled" ? existing : undefined;
  const copy: StoredEvent = {
    id: organiser.id,
    calendarKey,
    status: organiser.status,
    start: clone(organiser.start),
    end: clone(organiser.end),
    creatorRef: organiser.creatorRef,
    organizerRef: organiser.organizerRef,
    iCalUID: organiser.iCalUID,
    sequence: organiser.sequence,
    createdMs: live ? live.createdMs : nowMs,
    updatedMs: organiser.updatedMs,
    rev: existing?.rev ?? 0,
  };
  if (organiser.summary !== undefined) copy.summary = organiser.summary;
  if (organiser.description !== undefined) copy.description = organiser.description;
  if (organiser.location !== undefined) copy.location = organiser.location;
  if (organiser.visibility !== undefined) copy.visibility = organiser.visibility;
  if (organiser.guestsCanModify !== undefined) copy.guestsCanModify = organiser.guestsCanModify;
  if (organiser.attendees !== undefined) copy.attendees = clone(organiser.attendees);
  if (organiser.conference !== undefined) copy.conference = clone(organiser.conference);
  // A series is copied whole (each guest's calendar expands it); an instance keeps its place in the series.
  if (organiser.recurrence !== undefined) copy.recurrence = [...organiser.recurrence];
  if (organiser.recurringEventId !== undefined) copy.recurringEventId = organiser.recurringEventId;
  if (organiser.originalStart !== undefined) copy.originalStart = clone(organiser.originalStart);
  const colorId = live ? live.colorId : undefined;
  if (colorId !== undefined) copy.colorId = colorId;
  const transparency = live ? live.transparency : organiser.transparency;
  if (transparency !== undefined) copy.transparency = transparency;
  const shared = organiser.extendedProperties?.shared;
  const priv = live?.extendedProperties?.private;
  if (shared !== undefined || priv !== undefined) {
    copy.extendedProperties = {};
    if (priv !== undefined) copy.extendedProperties.private = clone(priv);
    if (shared !== undefined) copy.extendedProperties.shared = clone(shared);
  }
  return copy;
}
