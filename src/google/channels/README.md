# Google Calendar push channels (`google.channels`)

Mount `googleChannels` with `googleOAuth` and `googleCalendar` (any order).
Deliveries leave the fake through the transport the host passes as
`createFake({ outbound })`; without one every delivery fails.

| Endpoint | Modelled |
|---|---|
| `POST calendars/{id}/events/watch` | body `id`, `type` (`web_hook` or `webhook`), `address`, `token`, `params.ttl`, `expiration`, `kind` |
| `POST channels/stop` | body `id`, `resourceId` (the other channel fields a client echoes back are ignored); `204` |

## Watch

- Scopes and access as `events.list`: a calendar read scope, and at least
  `reader` on the calendar (`calendar.events.owned` reaches only the
  caller's own calendars). Otherwise Google's 401, 403 or `404 notFound`.
- `id`: 1 to 64 characters of `[A-Za-z0-9-_+/=]`. A live channel with the
  same id is `400 channelIdNotUnique`; an expired one's id can be reused.
- `address`: `https`, as Google requires. Plain `http` is accepted only for
  a loopback host (`127.0.0.0/8`, `::1`, `localhost`), because the system
  under test is a local server. The `push_https_only` quirk refuses that
  too. Anything else is `400 push.webhookUrlNotHttps`. Google's domain
  verification is not modelled.
- Lifetime on the fake clock: `params.ttl` (seconds, a string, at least 1),
  else `expiration` (epoch ms, in the future), else 7 days; capped at 30
  days (`GOOGLE_CHANNEL_MAX_TTL_S`, a best guess: Google documents no
  maximum for Calendar).
- Response: `{kind: "api#channel", id, resourceId, resourceUri, token?,
  expiration}` with `expiration` as a string of epoch ms. `resourceId` is
  one opaque value per calendar, shared by every channel on it.
  `resourceUri` is `https://www.googleapis.com/calendar/v3/calendars/{id as
  requested}/events?alt=json`.

## Delivery

On creation the channel gets a `sync` message; after every create, update
or delete on the watched calendar (by anyone: the watcher, another account
with write access, a seed) it gets an `exists` message. A `POST` with an
empty body and these headers:

| Header | Value |
|---|---|
| `X-Goog-Channel-ID` | the channel id |
| `X-Goog-Channel-Token` | the channel token (omitted when none was set) |
| `X-Goog-Channel-Expiration` | the expiry, RFC 1123 (`Tue, 13 Jan 2026 10:00:00 GMT`) |
| `X-Goog-Resource-ID`, `X-Goog-Resource-URI` | as in the watch response |
| `X-Goog-Resource-State` | `sync`, then `exists` |
| `X-Goog-Message-Number` | `1` for the sync, then rising per channel |

Delivery is the shared webhook dispatcher's: after its delay (default 100
real ms, or `POST /__fake/webhooks/flush`), a burst of changes coalesces
into one pending `exists` per channel, 5xx/429/transport failures retry,
and an expired or stopped channel's pending messages are skipped. The
dispatcher's quirks apply, scoped by the account that armed the channel
and by route `google.channels/channel.sync` or
`google.channels/channel.exists`: `webhook_drop`, `webhook_duplicate` (both
copies carry the same message number), `webhook_delay {ms}`,
`webhook_reorder` and `webhook_burst {size, maxHoldMs?}`.

## Stop

Only the account and OAuth client that armed a live channel can stop it;
anything else (unknown id, wrong `resourceId`, another account or client,
an expired or already stopped channel) is `404 notFound`. A missing `id`
or `resourceId` is `400 required`.

With `googleAttendees` mounted, a meeting's copy on a guest's calendar is
a write to that calendar, so the guest's channels get an `exists` push too
(`src/google/attendees/README.md`).

## Not modelled yet

Stopping delivery when the watcher loses access to the
calendar, `payload` and other channel types, the `User-Agent` Google sends,
watch query parameters (any is a 501), and Google's exact error wording
beyond `push.webhookUrlNotHttps` (best guesses until a recording pins it).
