# Google Calendar sharing (`google.sharing`)

Mount `googleSharing` after `googleOAuth` and `googleCalendar`. It adds the
ACL and calendar-list write endpoints, and makes the Calendar module's
events, `freeBusy` and calendar list follow the ACL. Host:
`www.googleapis.com`, under `/calendar/v3`.

| Endpoint | Modelled |
|---|---|
| `GET calendars/{id}/acl` | `maxResults` (default 100, max 250), `pageToken`, `fields` |
| `GET calendars/{id}/acl/{ruleId}` | `fields` |
| `POST calendars/{id}/acl` | `sendNotifications` (validated; no invitation mail), `fields` |
| `PUT`, `PATCH calendars/{id}/acl/{ruleId}` | as insert; PUT needs `role`, PATCH may omit it; a `scope` must be the rule's own |
| `DELETE calendars/{id}/acl/{ruleId}` | `204` |
| `POST users/me/calendarList` | body `{id}`; `fields` |
| `DELETE users/me/calendarList/{id}` | `204` |

## Rules

Scopes: `user` (an address), `domain` (every account whose address or
alias is at that domain) and `default` (everyone). `group` is a 501. Rule
ids are Google's: `user:<address>`, `domain:<domain>`, `default`, matched
case-insensitively; clients may send them encoded or not. Roles: `none`,
`freeBusyReader`, `reader`, `writerWithoutPrivateAccess`, `writer`,
`owner`.

- The ACL lists the owner's own rule (`user:<owner>`, `owner`) first. It
  isn't stored and can't be changed (`403 cannotChangeOwnAcl`).
- Managing the ACL needs `owner` on the calendar (its owner, or an `owner`
  rule): no access or `freeBusyReader` is `404 notFound`, less than owner
  `403 requiredAccessLevel`. Scopes: `calendar` or `calendar.acls` (plus
  `calendar.acls.readonly` for reads).
- An insert over an existing rule is `409 duplicate` and keeps the old
  role; change a role with PUT or PATCH, which answer `404` for a rule that
  doesn't exist.

## What a rule gives the grantee

The best matching rule decides; the calendar's owner always has `owner`.

| Role | Events | Private events of others | Writes | `freeBusy` |
|---|---|---|---|---|
| none | `404` | | | `errors: [{domain: "global", reason: "notFound"}]` |
| `freeBusyReader` | `404` | | | busy |
| `reader` | read | busy time only | `403` | busy |
| `writerWithoutPrivateAccess` | read | busy time only | yes, except others' private events (`403 requiredAccessLevel`) | busy |
| `writer`, `owner` | read | full | yes | busy |

"Busy time only": an event with `visibility` `private` or `confidential`
keeps `kind`, `etag`, `id`, `status`, `htmlLink`, `created`, `updated`,
`start`, `end`, `transparency`, `visibility`, `iCalUID`, `sequence` and
`eventType`, and loses the rest (`summary`, `description`, `location`,
attendees, extended properties, creator, organizer...). `visibility` is how
a client knows to show the event as "Busy"; a live run against Google with a
`writerWithoutPrivateAccess` viewer confirmed it stays. The event's creator
always sees it in full. Lists, gets and incremental sync hide alike, and
`fields` applies after. A list that filters on content (`q`,
`privateExtendedProperty`, `sharedExtendedProperty`, or a later page of
such a list) leaves hidden events out altogether, so a guessed title or
property can't reveal that one exists. The exact hidden shape is a best guess until a
recorded-shape test pins it.

The events list's `accessRole` and calendar-list entries show
`writerWithoutPrivateAccess` where the Calendar module alone would say
`writer`; `minAccessRole=writer` includes it.

## Calendar list

Sharing doesn't add the calendar to the grantee's list (Google stopped
auto-adding shared calendars); `calendarList.insert({id})` does, with the
grantee's live `accessRole`. Insert is idempotent (`200` again), and `404`
without access. Delete is `204`, `404` when not listed, `403` for the
caller's own primary; it doesn't touch the sharing. Deleting a rule drops
the calendar from the list of everyone it no longer reaches, and sharing
again doesn't bring it back.

## Quirks: `sharing_propagation_delay` and `revocation_lag`

Both take `{ms?, calls?}` (at least one) and delay what a rule change does
to the grantee's access, never what the ACL API shows:

- `sharing_propagation_delay`: a new rule, or a role raised.
- `revocation_lag`: a deleted rule, or a role lowered. A deleted rule is
  gone from `acl.list` and `acl.get` at once (`404`; inserting it again is
  a new rule, not a `409`) but keeps granting until the lag passes; then
  the calendar leaves the grantee's list as for an immediate delete.

Until the change settles, access checks see the role the rule gave before
it (none for a new rule). It settles once `ms` of fake time has passed and
`calls` access checks have seen the old role (both, when both are given).
An access check is one per events request, one per `freeBusy` item, one
per calendar-list entry read. Scope `accounts` matches the account changing
the ACL. A change to the same role changes nothing. Pending changes live in
the store, so they survive a snapshot.

## Seed

```json
{"googleSharing": {
  "acl": [{"calendar": "a@example.test", "scope": {"type": "user", "value": "b@example.test"}, "role": "writer"},
          {"calendar": "a@example.test", "scope": {"type": "domain", "value": "example.test"}, "role": "freeBusyReader"}],
  "calendarList": [{"account": "b@example.test", "calendar": "a@example.test"}]
}}
```

`calendar` is the owner's address. A calendar-list entry needs access from
a rule in the same seed or an earlier one.

## Not modelled

`group` scopes, ACL `showDeleted`/`syncToken` and `acl/watch`, the sharing
invitation mail, calendar-list `patch`/`update` and entry fields beyond
`id` (`hidden`, `selected`, colours, `summaryOverride`...), secondary
calendars, and Workspace's domain-wide default free/busy sharing (seed a
`domain` rule for it).
