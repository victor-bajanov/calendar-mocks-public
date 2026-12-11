# Google Calendar attendees (`google.attendees`)

Mount `googleAttendees` after `googleOAuth` and `googleCalendar`. It adds no
endpoint: it turns an event with attendees into a meeting across the
guests' calendars, on the Calendar module's shared data
(`googleCalendarData`) and without changing that module. It works with
`googleChannels` and `googleSharing` mounted or not.

## Copies

When an organiser creates or updates an event that lists attendees, each
attendee that is a Google account of the fake (by address or alias) gets a
copy on their primary calendar:

- Same `id` and `iCalUID` as the organiser's event, as on Google.
- `organizer`/`creator` are the organiser's; `self` flags follow the
  calendar the copy is on, so the guest's own entry carries `self: true`.
- Mirrored from the organiser's event: `status`, `summary`, `description`,
  `location`, `start`/`end`, `visibility`, `guestsCanModify`, `attendees`
  (every guest's answer), shared extended properties, the Meet,
  `sequence`, `updated`.
- Kept per copy: `colorId`, private extended properties (Google: "private
  to the copy of the event that appears on this calendar") and
  `transparency` (the guest's own busy/free choice; starts as the
  organiser's).
- An address no Google account holds gets no copy (an external guest). The
  organiser listed as an attendee gets none either. An event the guest
  already has with the same id (their own, not a copy) is left alone.
- Removing a guest cancels their copy (`status: "cancelled"`, as a deleted
  event); re-inviting them brings it back. Deleting the organiser's event
  cancels every copy, and so does deleting the organiser's account
  (`POST /__fake/accounts/delete`), as Google does when an organiser's
  account goes: each guest's incremental sync sees `status: "cancelled"`.

Every copy write goes through the shared data's `put`, so it lands in that
calendar's change log (sync tokens serve it) and pushes to that calendar's
live channels. One change writes each calendar at most once: the
propagation's own writes reach this module's listener synchronously and a
guard ignores them. A change only the organiser's copy shows (its colour,
its private properties) writes no copy.

## Answering (RSVP by patch)

A guest answers by `PATCH` (or `PUT`) of their copy with their own
`attendees[]` entry changed: `responseStatus`, `comment`,
`additionalGuests`. The answer goes onto the organiser's event (`updated`
moves, `sequence` doesn't) and every other copy. Other guests' answers in
the request are ignored (a stale echo can't undo someone else's answer). A
delegate with writer access to the guest's calendar answers as the guest.

- Deleting their copy is declining: the organiser's event shows them
  `declined`, and the copy stays cancelled across organiser updates until
  the organiser removes and re-invites them.
- A known guest's answer is theirs: an organiser's write that carries a
  different status for them (a client sending back a stale list) keeps the
  guest's. An external guest's status is the organiser's to set.

### What a guest can't change

Google calls the organiser's fields shared properties. A guest's write that
changes any of them (summary, description, location, start, end, status,
visibility, `guestsCanModify`, who is invited and who is optional, shared
extended properties, the Meet) is refused before anything is stored:

- `guestsCanModify` absent or false: `403 forbiddenForNonOrganizer`
  ("Shared properties can only be changed by the organizer of the event.",
  domain `calendar`). The wording is a best guess until a recording pins it.
- `guestsCanModify: true`: `501 fake_unimplemented` (edits by guests aren't
  modelled).

Sending a field back unchanged is fine, as are the per-copy fields. A
request the Calendar module would refuse anyway (no token, no access, a
malformed body) reaches it untouched, so its errors come first.

## A move resets answers

When the organiser's write changes `start` or `end`, every guest's answer
(the organiser's own entry excepted, and a guest who deleted their copy
stays `declined`) goes back to `needsAction`, on the organiser's event and
every copy, in the same write. Other changes keep the answers.

Quirk `rsvp_kept_on_time_change` (a switch, no params) keeps them instead,
to test a client against the opposite until a recording settles which one
the API does.

## `sendUpdates` and the notification outbox

No mail is sent. The emails Google would send are recorded, one per
recipient, in the `google.attendees` outbox
(`GET /__fake/outbox?source=google.attendees`), in order:

| Event | Kind (`method`) | To |
|---|---|---|
| organiser creates, or adds a guest | `invitation` (`REQUEST`) | each new guest |
| organiser changes a shared property or the guest list | `update` (`REQUEST`) | each remaining guest |
| organiser removes a guest | `cancellation` (`CANCEL`) | the removed guest |
| organiser deletes the event | `cancellation` (`CANCEL`) | every guest |
| a guest's answer changes | `reply` (`REPLY`, with `responseStatus`) | the organiser |

Recipients follow the request's `sendUpdates`: `all` everyone above (never
the organiser, except for a reply); `externalOnly` only guests no Google
account of the fake holds (so never a reply); `none` or absent nobody.

An entry: `{id, at, kind, method, from, to, organizer, calendarId, eventId,
iCalUID, summary?, start, end, sequence, sendUpdates, responseStatus?}`
(times ISO-8601 UTC). A reset empties it; a snapshot keeps it.

## State

Meetings (organiser calendar and event id to the last-seen times, guest
list with answers, and copies), the copy index and the outbox live in the
`google.attendees.state` slot, so a snapshot round-trips them and a reset
clears them.

## Not modelled

Copies on secondary calendars, guests' edits under `guestsCanModify`,
`guestsCanInviteOthers`/`guestsCanSeeOtherGuests`, a guest proposing a new
time, invitation emails in the guests' mailboxes, the organiser's own
notification settings, and a guest's answer to, change to or delete of one
instance of a recurring meeting they haven't been sent on its own (a 501;
an instance the organiser changed is a meeting of its own, answered and
declined like any).

## Recurring meetings

A series' copy carries its `recurrence`, so each guest's calendar expands
it. When the organiser changes one instance (an exception), every guest
gets that instance changed under the same id; a moved instance resets their
answer to it to `needsAction`, and their answer to the series stands. A
cancelled instance is cancelled on every guest's calendar. Guests hear an
update or cancellation per instance under `sendUpdates`, as for any
meeting.
