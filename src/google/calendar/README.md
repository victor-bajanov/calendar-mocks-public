# Google Calendar API v3 (`google.calendar`)

Mount `googleCalendar` after `googleOAuth` (requests authenticate with the
OAuth module's bearer tokens). Host: `www.googleapis.com`, under
`/calendar/v3`.

| Endpoint | Modelled |
|---|---|
| `GET calendars/{id}/events` | `timeMin`, `timeMax`, `singleEvents`, `orderBy` (`startTime` needs `singleEvents=true`; `updated`), `showDeleted`, `maxResults` (default 250, capped at 2500), `pageToken`, `syncToken`, `privateExtendedProperty`, `sharedExtendedProperty` (repeatable, all must hold), `q`, `fields` |
| `POST calendars/{id}/events` | `sendUpdates` (`all`/`externalOnly`/`none`), `conferenceDataVersion` (`0`/`1`), `fields` |
| `GET calendars/{id}/events/{eventId}` | `fields` |
| `PATCH`, `PUT calendars/{id}/events/{eventId}` | as insert; patch merges objects, `null` removes, arrays replace |
| `DELETE calendars/{id}/events/{eventId}` | `sendUpdates`; `204`, then `410 deleted` |
| `POST freeBusy` | `timeMin`, `timeMax`, `items[].id`, `timeZone` |
| `GET users/me/calendarList` | `minAccessRole`, `showHidden`, `showDeleted`, `maxResults`, `pageToken`, `fields` |
| `GET users/me/calendarList/{id}` | `fields` |

Calendar ids: `primary` or an account's address (its primary calendar,
created on first use, time zone `UTC` unless seeded). Another account's
calendar is `404 notFound` unless an access rule grants a role (below).

## Events

Writable fields: `id` (insert only; base32hex, 5 to 1024 characters),
`status` (`confirmed`/`tentative`), `summary`, `description`, `location`,
`colorId` (`1` to `11`), `transparency`, `visibility`, `guestsCanModify`,
`start`/`end` (`dateTime` with an offset, or wall time plus `timeZone`; or
`date` for all-day), `attendees` (`email`, `displayName`, `optional`,
`responseStatus`, `comment`, `additionalGuests`), `extendedProperties`
(`private`/`shared`, string values), `conferenceData.createRequest`
(`hangoutsMeet` only, honoured only with `conferenceDataVersion=1`),
`reminders` (`{useDefault: true}` only), `eventType` (`default` only).
Read-only fields a client sends back (`kind`, `etag`, `creator`, attendee
`self`...) are ignored. `recurrence` is modelled for daily and weekly
series (see Recurring events below); everything else is a 501.

Responses carry `kind`, `etag`, `id`, `status`, `htmlLink`, `created`,
`updated`, `creator`, `organizer`, `start`/`end` (in the event's `timeZone`
if it named one, else the calendar's; `Z` for UTC), `iCalUID`
(`<id>@google.com`), `sequence` (bumped when the time or location changes),
`reminders`, `eventType`, and `hangoutLink`/`conferenceData` for a Meet.
`self` flags are relative to the calendar the copy appears on, as Google
documents. A deleted event stays readable with `status: "cancelled"`.

## Sync

A list's last page carries `nextSyncToken`; `syncToken` returns every event
changed since, deletions as `cancelled`, paged like a full list. The fake
answers every changed event even when the first round had a window (a
superset of what Google may send). A token it can't serve (malformed,
another calendar's, stale after a reset) is `410 fullSyncRequired`; a
`syncToken` next to `timeMin`, `timeMax`, `orderBy`, `q`, an extended
property filter or `showDeleted=false` is `400 invalid`. Tokens are
self-contained, so they survive a snapshot export and import.

## Scopes

Read: `calendar`, `calendar.readonly`, `calendar.events`,
`calendar.events.readonly`, `calendar.events.owned` (own calendars only).
Write: `calendar`, `calendar.events`, `calendar.events.owned`. Free/busy:
`calendar`, `calendar.readonly`, `calendar.freebusy`. Calendar list:
`calendar`, `calendar.readonly`, `calendar.calendarlist`,
`calendar.calendarlist.readonly`. A missing scope is Google's 403
`insufficientPermissions`.

## Seed

```json
{"googleCalendar": {
  "calendars": [{"account": "a@example.test", "timeZone": "Australia/Sydney"}],
  "events": [{"calendar": "a@example.test", "id": "seeded01", "summary": "Standup",
              "start": {"dateTime": "2026-01-07T09:00:00Z"}, "end": {"dateTime": "2026-01-07T09:15:00Z"}}]
}}
```

Events are validated like an insert body; the accounts must exist (seed
them in `googleOAuth.accounts` or `accounts` in the same body).

## Extending: `googleCalendarData(ctx)`

The data lives in a shared service any module can reach, so push channels,
sharing and attendee copies can be separate modules:

- `addAccessRule((viewer, calendar) => role | null)`: grants `freeBusyReader`
  (free/busy only), `reader`, `writer` or `owner` on someone else's calendar.
  Readers may list and get; a write needs `writer` (`403 requiredAccessLevel`).
- `onChange((change) => …)`: hears every create, update and delete after it
  is stored, with the request's `sendUpdates` and the actor. Seeded events
  are announced once the seed commits.
- `listedCalendars`/`setListedCalendars`: calendar-list entries besides the
  viewer's primary.
- `put`, `event`, `events`, `findCalendar`, `roleOf`, `changes` (the change
  log behind sync tokens) and `renderGoogleEvent` for wire output.

## Modelled in other modules

Push channels (`events/watch`, `channels/stop`): `googleChannels`, see
`src/google/channels/README.md`. ACLs, calendar-list insert and delete and
delegated access: `googleSharing`, see `src/google/sharing/README.md`.
Attendee copies on guests' calendars, RSVPs and `sendUpdates`
notifications: `googleAttendees`, see `src/google/attendees/README.md`.

## Quirks

Enable with `PUT /__fake/quirks` (see the top-level README):

| Quirk | Params | Does | Scoped by |
|---|---|---|---|
| `sync_token_gone` | none | an events list with a `syncToken` answers `410 fullSyncRequired` ("Sync token is no longer valid, a full sync is required."), as when Google expires a token; a list without one is untouched and spends no use | the calendar's owner |
| `throttle` | `{status?: 429 \| 403 \| 503, reason?, retry_after?, n?, every?}` | every Calendar route answers `429` (default) or `403` with domain `usageLimits` and `reason` `rateLimitExceeded` "Rate Limit Exceeded" (default), `userRateLimitExceeded` "User Rate Limit Exceeded", `quotaExceeded` "Calendar usage limits exceeded." or `dailyLimitExceeded` "Daily Limit Exceeded"; or `503 backendError` "Backend Error" (no `reason`) with `Retry-After: <retry_after>` (default 1 s) instead of the handler: every request, the first `n`, or the first `n` of every `every` (counted per activation; setting the quirks again restarts the count) | the token's account |
| `hold_until_n` | `{n, maxHoldMs?}` | a calendar read (any GET, and `freeBusy` queries) runs its handler, then holds its response until `n` reads are waiting or `maxHoldMs` real ms (default 5000) pass, so concurrent readers see the same calendar; writes pass through (narrow with `scope.routes`) | the token's account |
| `calendar_write_rejected` | `{status?: 400 \| 422, reason?, message?}` | an event insert answers `400 invalid` "Invalid attendee email." (or the given status, reason and message) after its body checks, and writes nothing; other writes are untouched | the calendar's owner |

The `calendar_write_rejected` reason and message, and the 503 wording, are
best guesses until a recording pins them.

## Recurring events

A series is one event with `recurrence`: exactly one `RRULE` line
(`FREQ=DAILY` or `FREQ=WEEKLY`; `INTERVAL`, weekly `BYDAY` and `WKST`,
`COUNT` or `UNTIL` as `YYYYMMDDTHHMMSSZ` or a `YYYYMMDD` date, or no end)
and any `EXDATE` lines (`EXDATE:…Z`, `EXDATE;TZID=Zone:…`,
`EXDATE;VALUE=DATE:…`, comma-separated). The lines are stored and handed
back as written.

- **Zone.** A timed series needs `start.timeZone` (`400 required` "Missing
  time zone definition for start time."); its instances repeat at the same
  wall-clock time in that zone, across DST. An all-day series repeats in
  the calendar's zone.
- **Instances.** `<masterId>_<YYYYMMDDTHHMMSSZ>` (the original start in UTC)
  or `<masterId>_<YYYYMMDD>` (all-day), with `recurringEventId` and
  `originalStartTime`, the master's `iCalUID` and its fields, no
  `recurrence`. Untouched instances are computed on every read, never
  stored.
- **Lists.** `singleEvents=true` lists instances in the window (never the
  master), counted for `maxResults` and paged like any event, and sortable
  with `orderBy=startTime`. `singleEvents=false` lists the master once when
  any of its instances overlaps the window, and changed instances beside
  it.
- **One instance.** `GET`, `PATCH`/`PUT` and `DELETE` on an instance id.
  The first write stores an exception under that id; the series keeps its
  other instances. A delete stores a `cancelled` instance (shown with
  `showDeleted`; `410 deleted` on a second delete). An id that isn't an
  instance of the series, or names one in the other form (a date on a timed
  series, a date-time on an all-day one), is `404`.
- **The series.** A write to the master changes every instance not stored
  as an exception (exceptions keep their own fields). A write that moves
  the series (its start, all-day date or zone) or changes its recurrence
  lines (dropping them included) re-dates every instance under new ids;
  while the series has stored instances (exceptions or cancelled ones)
  such a write is a 501. Deleting the master cancels the series and its
  stored instances.
- **Sync.** An incremental round reports a changed or cancelled instance as
  itself (`recurringEventId`, `originalStartTime`), and a series edit as the
  master, as Google does without `singleEvents`.
- **Free/busy.** `freeBusy` counts every live instance at its own time.
- **Sharing.** A private series' instances are hidden like any private
  event (`googleSharing`).

Refused with a 501: other `FREQ`s, `BYDAY` with an ordinal or with
`FREQ=DAILY`, `BYSETPOS` and the other `BY*` parts, `RDATE`, `EXRULE`, more
than one `RRULE`, a floating `UNTIL`, a start that isn't an occurrence of
its rule, `recurrence` on an instance, a list with `singleEvents=true` and
no `timeMax` over an endless series, and an incremental round with
`singleEvents=true` that would have to expand a changed series, and moving
or reshaping a series that has stored instances. A rule that
doesn't parse is `400 invalid` "Invalid recurrence rule." (wording a best
guess). Not modelled: the `instances` route, `iCalUID` import of
instances, and how Google re-anchors or drops a series' stored instances
when the series moves.

## Not modelled yet

Secondary calendars, invitation mail, recurrence beyond daily and weekly series, `If-Match`, `updatedMin`, `iCalUID` filtering,
`timeZone` and `maxAttendees` list parameters. Error wording
other than the common reasons is a best guess until recorded-shape tests pin
it.
