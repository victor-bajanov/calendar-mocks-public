# Graph calendar (`graph-calendar`)

Microsoft Graph v1.0 events of a mailbox's default calendar on
`graph.microsoft.com`, under `/v1.0/me` and `/v1.0/users/{id | UPN}`.
Mount it after Entra: `createFake({ modules: [entra, graphCalendar] })`.
Every route takes an Entra Graph bearer (`authenticateGraphRequest`).

| Route | Models |
|---|---|
| `GET …/calendarView` | `startDateTime`/`endDateTime` (required; no offset = UTC; overlap, not containment), `$select`, `$top` (≤ 1000), `$skip`, `$orderby`, `$filter`, `$expand`; ordered by start; pages of 10 (or `$top`, or `odata.maxpagesize`) with `@odata.nextLink` (`$skip`) |
| `GET …/calendarView/delta` | first call: window + optional `$expand`; `@odata.nextLink` (`$skiptoken`) pages, `@odata.deltaLink` (`$deltatoken` only) at the end; the window and `$expand` are fixed at the first call; incremental rounds report created and updated events in the window, and `@removed` (`reason: deleted`) for an event the client had in the window that was deleted or left it; a token it can't serve is `410 SyncStateNotFound`, a bad skip token a 400; `$select`, `$top`, `$filter` are 501 (unsupported on delta) |
| `GET …/events` | `$filter`, `$select`, `$top`, `$skip`, `$orderby`, `$expand`; creation order |
| `POST …/events` | `201`; body fields `subject body start end isAllDay location{displayName} showAs sensitivity categories attendees isOnlineMeeting onlineMeetingProvider(teamsForBusiness) transactionId singleValueExtendedProperties`; a `transactionId` the mailbox already holds returns that event |
| `GET …/events/{id}` | `$select`, `$expand`; `404 ErrorItemNotFound`, `400 ErrorInvalidIdMalformed` |
| `PATCH …/events/{id}` | `200` with the event; the same fields; `categories` and `attendees` replace, extended properties upsert by id; a new `changeKey` and `lastModifiedDateTime` |
| `DELETE …/events/{id}` | `204`; `404` when gone |

- **Organizer**: an event created in a mailbox names it by its primary SMTP
  address (`attributes.mail`, default the address), not a UPN that differs
  from it; `isOrganizer` holds for either.
- **Ids**: each event has a REST id and an immutable id. Responses carry
  the immutable one under `Prefer: IdType="ImmutableId"`, the REST one
  otherwise; either addresses the event.
- **`Prefer`**: `IdType`, `outlook.timezone` (`UTC` only; times are always
  UTC, Graph's default), `odata.maxpagesize`, `outlook.body-content-type`.
  Any other preference is a 501.
- **Times**: `timeZone` on writes is `UTC` or an IANA zone (the wall time
  is read in it, and `originalStartTimeZone`/`originalEndTimeZone` name it);
  a Windows zone name is a 501. `dateTime` takes an optional fraction and
  an optional `Z` or offset.
  Responses: `2026-01-07T09:00:00.0000000` with `timeZone: "UTC"`;
  timestamps (`createdDateTime`) end in `Z`.
- **`$filter`**: `eq ne` on `id iCalUId subject showAs sensitivity type
  importance transactionId` (case-insensitive) and booleans `isCancelled
  isAllDay isOrganizer isOnlineMeeting`; `eq ne gt ge lt le` on
  `start/dateTime end/dateTime createdDateTime lastModifiedDateTime`;
  `and`, `or`, parentheses. Functions, `not`, lambdas are 501; a malformed
  clause is a 400.
- **`$orderby`**: `start/dateTime end/dateTime createdDateTime
  lastModifiedDateTime subject`, `asc`/`desc`.
- **`$expand`**: `singleValueExtendedProperties($filter=id eq '…' or …)`
  only (ids case-insensitive). The property is left out of an event none
  of whose properties match. Only `String {guid} Name x` properties.
- **Access**: own mailbox with `Calendars.ReadBasic`/`Read`/`ReadWrite`
  (or the `.Shared` ones); writes need `Calendars.ReadWrite(.Shared)`.
  Another mailbox needs `Calendars.Read.Shared`/`ReadWrite.Shared` **and**
  an access rule granting it (none by default: `403 ErrorAccessDenied`).
  An unknown user, one in another tenant, or a non-Microsoft address is
  `404 ErrorInvalidUser`.
- **Errors** are Graph's `{error: {code, message, innerError: {date,
  request-id, client-request-id}}}`. Codes used: `InvalidAuthenticationToken`,
  `ErrorAccessDenied`, `ErrorInvalidUser`, `ErrorItemNotFound`,
  `ErrorInvalidIdMalformed`, `ErrorInvalidParameter`,
  `RequestBroker--ParseUri`, `SyncStateNotFound`, `BadRequest`,
  `ErrorInvalidRequest` (bad body values; message wording is the fake's).

Not modelled (501 or absent): recurrence beyond daily and weekly series, other calendars
(`/calendars/{id}`), attachments, `instances`, Windows time zone names, `isOnlineMeeting` changes on PATCH. A personal account gets
a Teams join URL like a work one unless `msa_no_teams` is on (below).

## Recurring events

`POST …/events` (and `PATCH` on a single event or a master) takes
`recurrence`: a `patternedRecurrence` with a `daily` or `weekly` pattern
(`interval`; weekly `daysOfWeek` and `firstDayOfWeek`, default `sunday`)
and a `noEnd`, `endDate` (inclusive) or `numbered` range whose `startDate`
is the start's local date. The series repeats in the zone `start` named,
at the same wall-clock time across DST.

- **Master.** `type: "seriesMaster"`, the recurrence rendered as Graph does
  (`month`, `dayOfMonth`, `index` at their defaults, `endDate`
  `0001-01-01` without one, `recurrenceTimeZone` = the start's zone). Its
  `iCalUId` has no instance date. `GET …/events` lists masters (and single
  events), never occurrences or exceptions.
- **Occurrences.** `calendarView` and `calendarView/delta` expand each
  series in the window (counted for `$top` and page size): `type:
  "occurrence"`, `seriesMasterId`, `uid` = the master's `iCalUId`, an
  `iCalUId` of its own (the master's with the occurrence's date where
  Exchange keeps it, so an attendee's copy of an occurrence has the same
  one), and ids of their own (the fake derives them from the master's and
  the local date; Graph's are opaque). Never the master.
- **One occurrence.** `GET`, `PATCH` and `DELETE` on an occurrence id. The
  first write stores an `exception` under the same ids; a delete removes
  the occurrence from every read (`404` after).
- **The series.** A `PATCH` to the master changes every occurrence not
  stored as an exception (exceptions keep their own fields); a moved series
  (start, zone, all-day flag) or a changed recurrence moves every
  occurrence. While the series has exceptions or deleted occurrences, such
  a `PATCH` is a 501, and `recurrence: null` on a master always is.
  Deleting the master deletes its occurrences and exceptions.
- **Delta.** A round reports a changed occurrence (as the exception it
  became), `@removed` for a deleted one the client held, and, for a series
  edit, every occurrence the series has in the window plus `@removed` for
  any it no longer has. A series edit's occurrences all come in one page
  (a page may run over the page size).
- **`getSchedule`** counts every occurrence; `isRecurring` and
  `isException` follow the item.
- **`$filter`** `type eq 'occurrence'` (and the other types) works.

Refused with a 501: `absoluteMonthly`, `relativeMonthly` and the yearly
patterns, `daysOfWeek` on a daily pattern, a range `startDate` other than
the start's date, a `recurrenceTimeZone` other than the start's zone, a
start that isn't an occurrence of its pattern (deleted occurrences don't
count), `recurrence` on an occurrence or exception, `recurrence: null` on
a master, a series whose `iCalUId` (a seeded one) is shorter than 40
characters (occurrences carry their date in characters 33-40), and moving or reshaping a series that has exceptions or deleted
occurrences. A malformed pattern or range is `400 ErrorInvalidRequest`
(wording the fake's). Not modelled: `instances`,
`cancelledOccurrences`/`exceptionOccurrences` (beta), and how Exchange
re-anchors or drops exceptions when a series moves.

## Quirks

Enable with `PUT /__fake/quirks` (see the top-level README):

| Quirk | Params | Does | Scoped by |
|---|---|---|---|
| `sync_token_gone` | none | a `calendarView/delta` call with a `$deltatoken` answers `410 SyncStateNotFound`, as when Graph drops the sync state; an initial round (and its `$skiptoken` pages) is untouched and spends no use | the mailbox's owner |
| `throttle` | `{status?: 429 \| 503, retry_after?, n?, every?}` (no `reason`: Graph has none, so an activation that gives one must scope `modules` to Google) | every route answers `429 TooManyRequests` (or `503 ServiceNotAvailable`) with `Retry-After: <retry_after>` (default 1 s) instead of the handler: every request, the first `n`, or the first `n` of every `every` (counted per activation) | the token's account |
| `hold_until_n` | `{n, maxHoldMs?}` | a read (any GET: `calendarView`, events, delta) runs its handler, then holds its response until `n` reads are waiting or `maxHoldMs` real ms (default 5000) pass, so concurrent readers see the same calendar; writes pass through (narrow with `scope.routes`); `n` counts this module's reads only | the token's account |
| `calendar_write_rejected` | `{status?: 400 \| 422, code?, message?}` | `POST events` answers `400 ErrorInvalidRecipients` (or the given status, code and message) and creates nothing; updates are untouched | the mailbox's owner |
| `msa_no_teams` | `{code?, message?}` | `POST events` with `isOnlineMeeting: true` in a personal (MSA) mailbox answers `400 BadRequest` and creates nothing; a work mailbox, or a create without an online meeting, is untouched and spends no use | the mailbox's owner |

The codes and messages of `calendar_write_rejected` and `msa_no_teams` are
best guesses until a recording pins them; the params let a run match one.

Served by other modules on the same store: `accept`/`decline`/`cancel` and
attendee copies (`graph-attendees`, `src/microsoft/attendees/README.md`);
`getSchedule`, `calendarPermissions`, `/calendars` and `/users`
(`graph-directory`, `src/microsoft/directory/README.md`); change
notifications (`graph-subscriptions`,
`src/microsoft/subscriptions/README.md`).

## Seed

```json
{ "graphCalendar": { "events": [
  { "mailbox": "alice@contoso.test", "iCalUId": "040000008200E00074C5B7101A82E00800000000AA",
    "subject": "Standup", "start": { "dateTime": "2026-01-07T09:00:00", "timeZone": "UTC" },
    "end": { "dateTime": "2026-01-07T09:15:00", "timeZone": "UTC" }, "showAs": "busy" } ] } }
```

Each event is a `POST /events` body plus `mailbox` (a Microsoft account's
address) and an optional `iCalUId`. A bad event rejects the whole seed.

## The shared store (`graphCalendars(ctx)`)

One instance per fake, so other Microsoft modules reach the same calendars
without importing this one:

- `create(owner, body, {iCalUId?, organizer?, responseStatus?, init?, silent?, origin?})`,
  `update`, `remove`, `get` (either id), `list`, `findByICalUId`: a
  meeting's attendee copies are `create` calls with the organiser's
  `iCalUId` and `organizer`; `init` sets fields no body can (an attendee
  list's statuses, the organiser's join URL) before the event is stored.
- `mutate(owner, id, change, {silent?, origin?})`: changes stored fields no
  `PATCH` body sets (`responseStatus`, attendees' `status`, `isCancelled`)
  as one update. A `PATCH` naming `responseStatus` or `isCancelled` stays a
  501 (strict by default).
- `onWrite(listener)`: every create, update and delete (`{kind, owner,
  before, after, origin?}`), for subscriptions and attendee fan-out; `origin`
  is the writer's tag, so a listener skips its own writes. Seeds are silent.
- `addReadView(view)` / `view(principal, owner, event)`: what a principal
  reads of a mailbox's event. Every read route (calendarView, delta,
  events, events/{id}) and the event a create or `PATCH` hands back go
  through the views; `$filter` matches the viewed event. Sharing registers
  the private-item mask here.
- `addAccessRule(({principal, owner, need}) => boolean)`: grants another
  mailbox (`need` is `read` or `write`), for sharing and delegation.
- `changes`, `collection(owner)`, `positionsBetween`: the change log and position history behind delta.

State lives in the slots `graph-calendar-store.events` and
`graph-calendar-store.changes`, so snapshots keep events, both id forms
and delta links valid.
