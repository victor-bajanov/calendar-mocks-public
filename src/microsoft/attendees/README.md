# Graph meeting attendees (`graph-attendees`)

Exchange keeps a copy of a meeting in each attendee's mailbox, linked to
the organiser's by `iCalUId`. This module keeps those copies in step with
the organiser's event and models the RSVP actions. Mount it after Entra and
the Graph calendar (sharing and mail are optional):
`createFake({ modules: [entra, graphCalendar, graphDirectory, graphMail, graphAttendees] })`.

| Route | Models |
|---|---|
| `POST …/events/{id}/accept` | `{comment?, sendResponse?}`, `202` with no body |
| `POST …/events/{id}/tentativelyAccept` | the same |
| `POST …/events/{id}/decline` | the same (`proposedNewTime` is a 501) |
| `POST …/events/{id}/cancel` | `{comment?}`, `202`; the organiser's copy only |

Under `/v1.0/me` and `/v1.0/users/{id | UPN}`. The caller needs
`Calendars.ReadWrite` (`Calendars.ReadWrite.Shared` and write access for
another mailbox, as for `PATCH`), and the calendar module's id and access
errors apply (`400 ErrorInvalidIdMalformed`, `404 ErrorItemNotFound`,
`403 ErrorAccessDenied`, `404 ErrorInvalidUser`).

## Copies

- **Create.** An event created with attendees gives every attendee that
  is a Microsoft account of the fake (any tenant, personal accounts too;
  aliases resolve) its own copy: own ids, the same `iCalUId`,
  `isOrganizer: false`, `organizer` the organiser, `responseStatus`
  `{response: "notResponded", time: "0001-01-01T00:00:00Z"}`, `showAs`
  `tentative` (Exchange files a new request tentatively), the organiser's
  subject, body, times, location, sensitivity, Teams join URL and attendee
  list (every `status` `none`). Categories and extended properties are the
  organiser's own and are not copied. Any other address (a Google account,
  an unknown one) stays on the organiser's attendee list only. The
  organiser never gets a second copy, even when listed. A `transactionId`
  retry makes no new copies.
- **Update.** When the organiser (or a delegate) changes the subject, body,
  times, all-day flag, location or sensitivity, every copy follows and
  keeps its response. A **time change resets every response**: copies go
  back to `notResponded`/`tentative`, and the organiser's
  `attendees[].status` to `none` (already in the `PATCH` response). This is
  the fake's reading of Exchange (an update with a new time is a new
  request); it isn't confirmed by a recording, so
  `createGraphAttendeesModule({ resetResponsesOnMove: false })` keeps the
  responses instead. A change that isn't the meeting's (categories,
  extended properties, `showAs`) leaves the copies alone. An update brings
  a copy the attendee declined or deleted back, unanswered.
- **Attendee list.** A removed attendee's copy is cancelled; an added one
  gets a copy (a re-added one gets theirs back, unanswered).
- **Cancel.** Deleting the organiser's copy, or `POST /cancel`, sets every
  copy `isCancelled: true` and its subject to `Canceled: <subject>`. The
  copy stays on the attendee's calendar until they delete it. Only the
  organiser cancels (`400 ErrorInvalidRequest` on a copy).
- **Attendee changes** to their own copy (categories, a `PATCH`, a
  `DELETE`) stay in their mailbox.

## Responses

- `accept`: the copy's `responseStatus` `accepted` (time now) and `showAs`
  the organiser's; `tentativelyAccept`: `tentativelyAccepted`, `showAs`
  `tentative`; `decline`: the copy is removed from the attendee's calendar
  (Exchange moves it to Deleted Items; a subscriber sees a deletion).
- With `sendResponse` (default true) the organiser's copy records the
  response on the attendee's `attendees[]` entry (matched by account, so an
  alias on the invitation works). With `sendResponse: false` the organiser
  hears nothing, as Graph.
- Refused with `400 ErrorInvalidRequest` (wording is the fake's): the
  organiser answering their own meeting (any event the caller organised,
  attendees or not) and a cancelled copy. A bad body is a 400, an unknown
  field a 501.

## Mail

On by default (`createGraphAttendeesModule({ mail: false })` turns it
off). Through the shared mailboxes, so it lands in the Inbox of any fake
account, Google ones included:

| When | From → to | Subject |
|---|---|---|
| create; attendees added; a meeting change (to those staying) | organiser → attendees | `<subject>` |
| attendees removed; delete; cancel (body: the comment) | organiser → attendees | `Canceled: <subject>` |
| a response with `sendResponse` (body: the comment) | attendee → organiser | `Accepted:` / `Tentative:` / `Declined: <subject>` |

The sender's copy is in their Sent Items. These are plain messages: no
`eventMessage` type, `meetingMessageType` or `.ics` attachment (the stored
message's `meta` carries `meetingMessageType` and `iCalUId`).

## Notifications

Copies are written through the Graph calendar store, so a subscription on
an attendee's mailbox hears `created` for a new copy, `updated` for a
change or a cancellation, `deleted` for a decline; the organiser's hears
`updated` for a response.

## Quirk

`throttle {status?: 429 | 503, retry_after?, n?, every?}`: `accept`,
`tentativelyAccept`, `decline` and `cancel` answer `429 TooManyRequests` (or
`503 ServiceNotAvailable`) with `Retry-After` instead of the handler, and
record nothing, in the burst pattern described in
`src/microsoft/graph-calendar/README.md`. Scoped by the token's account.

## Seed

```json
{ "graphAttendees": { "meetings": [
  { "mailbox": "alice@contoso.test", "subject": "Sync",
    "start": { "dateTime": "2026-01-07T09:00:00", "timeZone": "UTC" },
    "end": { "dateTime": "2026-01-07T10:00:00", "timeZone": "UTC" },
    "attendees": [{ "emailAddress": { "address": "dave@contoso.test" } }],
    "responses": { "dave@contoso.test": "accepted" } } ] } }
```

Each meeting is a `POST /events` body plus `mailbox` (the organiser), an
optional `iCalUId` and optional `responses` (`accepted`,
`tentativelyAccepted`, `declined`, as sent with `sendResponse`). The copies
are created with it. Seeding is silent: no notifications, no mail. (A
`graphCalendar` seed event never fans out.)

Recurring meetings: a series' copy carries the recurrence, so the
attendee's mailbox expands it, and each occurrence has the same `iCalUId`
in both mailboxes. The organiser's change to one occurrence changes the
attendee's (an exception there too; a move resets their response); a
cancelled occurrence becomes `isCancelled` "Canceled: …" in theirs; an
attendee's `accept`/`tentativelyAccept`/`decline` on one occurrence answers
that occurrence only. When the series is cancelled or deleted, or the
attendee is removed from it, every occurrence in their mailbox reads
cancelled, answered or changed ones included.

Not modelled: monthly and yearly series, `forward`, `proposedNewTime`, `instances`,
`responseRequested: false`, `hideAttendees`, optional-vs-required
differences, resource (room) auto-accept, a delegate receiving the
principal's requests, organiser copies in a Google calendar (a Google
organiser's invitation reaches a Graph attendee as mail only).
