/**
 * Private items as a reader without private access sees them. Exchange
 * hides an event whose `sensitivity` is `private` (not `personal` or
 * `confidential`) from anyone but the owner and a
 * `delegateWithPrivateEventAccess` delegate: its time and free/busy stay,
 * its details go. The placeholder subject is the fake's choice ("Private");
 * a live recording should confirm Exchange's wording.
 */

import type { StoredEvent } from "../graph-calendar/event.ts";

export const PRIVATE_SUBJECT = "Private";

/**
 * The event with its details removed: subject, body, location, attendees,
 * categories, extended properties, the Teams join URL and the
 * `transactionId` (both readable and `$filter`-able otherwise).
 */
export function maskPrivate(ev: StoredEvent): StoredEvent {
  return {
    ...ev,
    subject: PRIVATE_SUBJECT,
    body: { contentType: ev.body.contentType, content: "" },
    location: null,
    attendees: [],
    categories: [],
    extendedProperties: [],
    joinUrl: null,
    transactionId: null,
  };
}
