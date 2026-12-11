# Graph subscriptions (`graph-subscriptions`)

Microsoft Graph v1.0 change-notification subscriptions on Outlook events,
on `graph.microsoft.com/v1.0/subscriptions`. Mount it after Entra and the
Graph calendar, and give the fake an outbound transport (the handshake and
the notifications go through `ctx.outbound`):
`createFake({ modules: [entra, graphCalendar, graphSubscriptions], outbound })`.

| Route | Models |
|---|---|
| `POST /subscriptions` | `201` with Graph's subscription entity. Body: `changeType` (comma list of `created`, `updated`, `deleted`), `notificationUrl`, `lifecycleNotificationUrl?`, `resource`, `expirationDateTime`, `clientState?` (≤ 128 chars), `latestSupportedTlsVersion?` (`v1_0`..`v1_3`, default `v1_2`), `includeResourceData?` (false only; true is a 501). Any other field is a 501 |
| `GET /subscriptions/{id}` | the entity |
| `PATCH /subscriptions/{id}` | `expirationDateTime` (renew) and `notificationUrl`; any other field is a 501 |
| `DELETE /subscriptions/{id}` | `204`; queued notifications are skipped |

- **Resource**: a mailbox's default-calendar events, `me/events`,
  `me/calendar/events`, `users/{id | UPN}/events`,
  `users/{…}/calendar/events`, with or without a leading `/`, segments
  case-insensitive. `…/calendars/{id}/events`, `messages`, `contacts`,
  `mailFolders` and non-mailbox roots are 501; anything else under `me` or
  `users/{x}` is 400 `InvalidRequest`.
- **Access**: own mailbox needs a calendar read scope (`Calendars.ReadBasic`
  and up, or a `.Shared` one); another mailbox needs `Calendars.Read.Shared`
  or `Calendars.ReadWrite.Shared` (missing: 403 `ExtensionError`) and a
  Graph calendar access rule granting read (none: 403 `ErrorAccessDenied`).
  An unknown user, or one in another tenant, is 404 `ErrorInvalidUser`.
- **Validation handshake** (create, and a PATCH that changes
  `notificationUrl`): `POST <url>?validationToken=<token>` (`&` when the URL
  has a query; the token form-encoded, spaces as `+`), `content-type:
  text/plain`, no body, once for `notificationUrl` and once for
  `lifecycleNotificationUrl`. The endpoint must answer 200 `text/plain`
  with the token exactly, within 10 s of real time (not the fake clock).
  Otherwise 400 `ValidationError` ("…must respond with 200 OK…", "…must
  exactly match validationToken…", "Subscription validation request
  timeout.") and nothing is created. Journaled as outbound
  `graph-subscriptions/subscriptions.validate`.
- **Addresses**: `https://` anywhere; `http://` only on a loopback host
  (a local subscriber; Graph itself takes HTTPS only).
- **Expiry**: after now and at most 4230 minutes ahead on the fake clock,
  else 400 `InvalidRequest`. An expired subscription gets no notifications
  and is 404 to GET, PATCH and DELETE (Graph removes it).
- **Ownership**: GET, PATCH and DELETE see only the caller's own
  subscriptions (same user, same app); anyone else's is 404
  `ResourceNotFound`.
- **Ids**: a subscription created under `Prefer: IdType="ImmutableId"` gets
  immutable event ids in its notifications, else REST ids. `Prefer` is
  parsed as on the calendar routes.

## Notifications

Every create, update and delete of an event in the watched mailbox, by
anyone (the owner, a delegate, a seed is silent), queues one notification
per live subscription whose `changeType` covers it, through the shared
webhook dispatcher (delay, retries, flush and the `webhook_*` quirks,
scoped to the watched mailbox; route `graph-subscriptions/notifications`):

```json
{ "value": [ {
  "subscriptionId": "…", "subscriptionExpirationDateTime": "2026-01-09T08:00:00.0000000Z",
  "changeType": "updated", "resource": "Users/{oid}/Events/{id}",
  "resourceData": { "@odata.type": "#Microsoft.Graph.Event", "@odata.id": "Users/{oid}/Events/{id}",
                    "@odata.etag": "W/\"{changeKey}\"", "id": "{id}" },
  "clientState": "…", "tenantId": "{tid}" } ] }
```

A deleted event's `resourceData` has no `@odata.etag`; `clientState` is
left out when the subscription has none. One change per notification (no
batching).

## Lifecycle notifications

`POST /__fake/graph/subscriptions/lifecycle {id, event}` queues a lifecycle
notification to the subscription's `lifecycleNotificationUrl`: `event` is
`reauthorizationRequired`, `missed` (the subscription stays) or
`subscriptionRemoved` (the subscription is removed first). Body
`{value: [{subscriptionId, subscriptionExpirationDateTime, tenantId,
clientState?, lifecycleEvent}]}`. 404 for an unknown or expired
subscription, 409 when it has no lifecycle URL. Graph never sends these on
its own here.

## Quirks

`subscription_refused {status?: 400 | 403, code?}` (default 403
`ExtensionError`, "Operation: Create; Exception: [Status Code: Forbidden;
…]"): the create is refused before any handshake. Scope it by the watched
mailbox (`accounts`), or by route: the create checks
`graph-subscriptions/subscriptions.create/delegated` when the caller watches
another mailbox and `…/own` when its own. `graph_subscription_refused` is
the same quirk under the quirk catalogue's name (same params, same scopes);
enable either.

`graph_no_delete_notifications` (no params): a deletion in a watched mailbox
queues no `deleted` notification for any subscription; creates and updates
still notify, and `calendarView/delta` still reports the deletion. One use
per deletion. Scope it by the mailbox (`accounts`: the delegated principal
whose deletions go unreported), or by route `graph-subscriptions/notifications`.

Not modelled: subscription listing, `reauthorize`, rich notifications
(`includeResourceData`), `notificationQueryOptions`, encryption, other
resources, Graph's own lifecycle events, the per-mailbox subscription cap.
