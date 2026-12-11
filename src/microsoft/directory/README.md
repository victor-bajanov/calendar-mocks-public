# Graph sharing and directory (`graph-directory`)

Calendar sharing, free/busy and the user directory of Microsoft Graph v1.0
on `graph.microsoft.com`, under `/v1.0/me` and `/v1.0/users/{id | UPN}`.
Mount it after Entra and the Graph calendar:
`createFake({ modules: [entra, graphCalendar, graphDirectory] })`.
Every route takes an Entra Graph bearer and accepts the same `Prefer`
header as the calendar routes.

| Route | Models |
|---|---|
| `GET …/calendar` | the default calendar: `id name color hexColor isDefaultCalendar changeKey canShare canViewPrivateItems canEdit isRemovable isTallyingResponses allowedOnlineMeetingProviders defaultOnlineMeetingProvider owner{name,address}`; `$select` (`id` always comes back). Another mailbox needs a `.Shared` scope and read access (`403 ErrorAccessDenied`); `canEdit` and `canViewPrivateItems` follow the caller's role |
| `GET /me/calendars` | the default calendar, then each calendar the mailbox added (seeded, see below); `$select`, `$top`, `$skip`, pages of 10 with `@odata.nextLink` |
| `GET/POST …/calendar/calendarPermissions` | list; create `{emailAddress{address,name?}, role, isInsideOrganization?, isRemovable?}` (`201`; the last two are computed, not taken) |
| `GET/PATCH/DELETE …/calendar/calendarPermissions/{id}` | `PATCH` takes `role` only; `DELETE` is `204`; an unknown id is `404 ErrorItemNotFound` |
| `POST …/calendar/getSchedule` | `schedules` (1–20 addresses), `startTime`/`endTime` (`timeZone: "UTC"` only, else 501), `availabilityViewInterval` (5–1440, default 30) |
| `GET /users/{id | userPrincipalName}` | `$select`; object id or UPN (case-insensitive) only, as Graph: a mail address that isn't the UPN, or an alias, is `404 Request_ResourceNotFound` |
| `GET /users` | `$filter`, `$select`, `$top` (1–999, default 100), `$count` (needs `ConsistencyLevel: eventual`, else 400), `@odata.nextLink` with `$skiptoken` |

## Sharing model

Per mailbox, as `GET calendarPermissions` shows it:

- **My Organization** (`id` `RGVmYXVsdA==`, not removable, inside the
  organisation): the role every work account of the owner's tenant falls
  back to. Exchange Online's default, `freeBusyRead`.
- **Anonymous** (`QW5vbnltb3Vz`, not removable): `none`. Shown, but it
  grants nothing here (no published calendars).
- **A user's entry** (`id` = base64 of `ExchangePublishedUser.<address>`,
  removable): `isInsideOrganization` when the address is a work account of
  the owner's tenant. Inside, every role is allowed, delegates included;
  outside (another tenant, a personal account, an unknown address),
  `none`/`freeBusyRead`/`limitedRead`/`read`.
- A personal (MSA) mailbox has no organisation: no fixed entries.

What a principal holds on another mailbox: the owner's entry for them
(matched by account, address or alias; it overrides the default either
way), else the My Organization role when both are work accounts of one
tenant, else `none`. No organisation relationship or federation is
modelled, so another tenant or a personal mailbox is never readable unless
named (and even then not through `getSchedule`, below).

| Role | Events (calendarView, events) | `GET calendar` | `getSchedule` |
|---|---|---|---|
| `none` | 403 | 403 | `ErrorNoFreeBusyAccess` |
| `freeBusyRead` | 403 | 403 | status and times |
| `limitedRead` | 403 | 403 | + subject, location |
| `read` | read | `canEdit: false` | + subject, location |
| `write`, `delegateWithoutPrivateEventAccess` | read, write | `canEdit: true` | + subject, location |
| `delegateWithPrivateEventAccess` | read, write | `canViewPrivateItems: true` | + private items' details |

The module registers this as an access rule on the Graph calendar store, so
the calendar module's `/users/{id}/…` routes follow it.

**Private items.** An event with `sensitivity: "private"` (not `personal` or
`confidential`) in another mailbox reads, for anyone but the owner and a
`delegateWithPrivateEventAccess` delegate, as its time and free/busy only:
`subject` `Private`, empty body and `bodyPreview`, no location, attendees,
categories, extended properties, Teams join URL (`onlineMeeting: null`) or
`transactionId`; ids, `iCalUId`, times, `showAs`,
`sensitivity` and `organizer` stay. Every event read route (calendarView,
delta, events, events/{id}, a write delegate's own `PATCH` response) and
`$filter` see the masked event (a read view on the Graph calendar store,
`private.ts`). The placeholder subject is the fake's choice; a live
recording should confirm Exchange's wording.

Only the owner manages a calendar's permissions (`/users/{other}/…` is 403);
listing needs `Calendars.Read`, writing `Calendars.ReadWrite`. Refusals are
`400 ErrorInvalidParameter` (the wording is the fake's): a missing address,
an unknown role, a role outside the entry's `allowedRoles`, the owner's own
address, a second entry for one address, a `PATCH` of anything but `role`,
deleting a fixed entry. Creating an entry sends no sharing invitation, and
the recipient's `/me/calendars` doesn't list it until they "accept" (seed
`sharedCalendars`).

**Added calendars.** A `/me/calendars` entry for someone else's calendar is a
link in the viewer's own mailbox. Its `canEdit` follows role changes while
the permission exists, and outlives the permission's removal (live
Exchange behaviour), so a client must confirm against `GET
/users/{owner}/calendar`.

## getSchedule

Answered as the signed-in user (on `/users/{id}/calendar/getSchedule` too,
which also needs read access to that mailbox). Per schedule, in request
order, `scheduleId` echoing the address as given:

- the caller's own, or a tenant colleague they can see: `availabilityView`,
  `scheduleItems` (`isPrivate`, `status` from `showAs`; `subject`,
  `location`, `isMeeting`, `isRecurring`, `isException` from `limitedRead`
  up, and for a private item only for the owner or a private-access
  delegate; `start`/`end` in UTC), `workingHours` (Monday–Friday 08:00–17:00
  UTC). Free events are listed; cancelled ones aren't.
- `availabilityView`: one digit per interval (`0` free, `1` tentative, `2`
  busy, `3` oof, `4` workingElsewhere; the strongest in the slot wins, oof
  over busy over tentative over workingElsewhere). The first slot starts at
  `startTime` rounded down to a multiple of the interval from the epoch; the
  last ends at or after `endTime`.
- an address no Microsoft account holds: `error.responseCode
  ErrorMailRecipientNotFound`.
- one the caller can't see (`none`, another tenant, a personal mailbox):
  `error.responseCode ErrorNoFreeBusyAccess`.

An error entry is `{scheduleId, availabilityView: "", error: {message,
responseCode}}`; the request itself is still `200`.

## Users

Properties: the default set (`businessPhones displayName givenName jobTitle
mail mobilePhone officeLocation preferredLanguage surname userPrincipalName
id`) plus `userType accountEnabled proxyAddresses` on `$select`. `id` is the
object id (the account's subject), `userPrincipalName` the address, `mail`
the `attributes.mail` (default the address; `null` for none: the primary
SMTP address, which mail and meetings carry where the UPN differs; list it
in `aliases` too so mail and invitations to it are delivered), `givenName`,
`surname`, `jobTitle` from attributes of those names. A directory holds the
work accounts of the caller's tenant; a personal account sees only itself.
Scopes: `User.ReadBasic.All` or `User.Read.All` (`User.Read` for oneself),
else `403 Authorization_RequestDenied`.

`$filter`: `<property> eq '<value>'` (`''` escapes a quote; case-insensitive)
on `id mail userPrincipalName displayName givenName surname userType`,
joined by `and`/`or`, with parentheses. Functions, lambdas
(`proxyAddresses/any(...)`) and other operators are 501; a malformed clause
or unknown property is `400 Request_BadRequest`.

## Quirks

`throttle {status?: 429 | 503, retry_after?, n?, every?}`: every route of
this module (getSchedule included) answers `429 TooManyRequests` (or `503
ServiceNotAvailable`) with `Retry-After` instead of the handler, in the
burst pattern described in `src/microsoft/graph-calendar/README.md`. Scoped
by the token's account.

`hold_until_n {n, maxHoldMs?}`: a read (`getSchedule`, and any GET) runs its
handler, then holds its response until `n` of this module's reads are
waiting or `maxHoldMs` real ms (default 5000) pass; writes pass through.
Scoped by the token's account; see `src/microsoft/graph-calendar/README.md`.

`exchange_freebusy_stuck`: every getSchedule schedule answers
`ErrorNoFreeBusyAccess`, whatever the sharing says (the live incident: after
repeated My Organization changes Exchange read 5037 for one mailbox, to
everyone, for about two hours). `scope.accounts` names the stuck mailboxes
(matched against each schedule's target, not the caller); `times` counts
schedules answered.

```json
{ "quirks": [{ "name": "exchange_freebusy_stuck", "scope": { "accounts": ["carol@contoso.test"] } }] }
```

`sharing_propagation_delay {ms?, calls?}`: a user entry created, or its role
raised, shows in `calendarPermissions` at once, but the grantee keeps what
they held before (the My Organization role inside the tenant, else nothing)
for `ms` of fake time and/or `calls` access checks (event reads and writes,
`getSchedule`). Lowering or removing is immediate. Scope it by the owner
making the change. The Google sharing module defines the same name with the
same params, so one activation covers both providers.

## Seed

```json
{ "graphDirectory": {
  "defaults": [{ "mailbox": "dave@contoso.test", "organization": "none" }],
  "permissions": [{ "mailbox": "dave@contoso.test", "address": "alice@contoso.test", "role": "delegateWithPrivateEventAccess" }],
  "sharedCalendars": [{ "mailbox": "alice@contoso.test", "owner": "dave@contoso.test" }] } }
```

`defaults` sets the fixed entries (`organization`, `anonymous`; work
mailboxes only), `permissions` adds user entries (same rules as `POST`),
`sharedCalendars` adds an owner's calendar to a mailbox's list (the share
accepted). A bad item rejects the whole seed. Seed sections can be posted
mid-run.

## The shared service (`graphSharing(ctx)`)

`holding(principal, owner)`, `permissions`, `permission`, `create`,
`setRole`, `remove`, `addLink`, `links`: for other modules (such as
`graph-attendees`) that need the same rules. State lives in the slot
`graph-sharing.state`, so snapshots keep it.

Not modelled: calendars other than the default (`/calendars/{id}`, its
permissions), sharing invitations, a delay before a permission removed or
lowered stops working (`sharing_propagation_delay` covers a new or raised
one only; `exchange_freebusy_stuck` covers stuck free/busy), the
maximum `getSchedule` window, `$orderby`/`$search` on users, guest
(`#EXT#`) users, organisation relationships.
