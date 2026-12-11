# Recording scrubber

Turns raw captures of real provider traffic into recordings that are safe to
commit and publish. Raw captures never enter this repo; only the scrubber's
output does, after a human has reviewed the scrubbed diff and the release
leak guard has passed it.

```bash
npm run scrub -- --in <raw capture dir> --out recordings/<set> [--terms <file>]
# or: node src/scrub/cli.ts ...   (Node 22.18+, type stripping; no build step)
```

- `--in`: a directory of capture files (`*.json`, searched recursively). All
  of them form **one capture set**, scrubbed in path order with one shared
  mapping, so the same real value becomes the same placeholder in every file.
  Name the files so path order is capture order (a zero-padded sequence).
- `--out`: written as `<out>/<provider>/<endpoint>/<nnnn>.json`. `provider`
  is `google`, `microsoft` or `other` (by request host). `endpoint` is the
  lower-case method and the path segments joined by `_`, every segment that
  held an id folded to `id` (`get_calendar_v3_calendars_id_events`,
  `patch_v1-0_me_events_id`). The CLI refuses to overwrite a file, to write
  inside `--in`, and writes nothing if any capture is malformed.
- `--terms`: a file of the capturing application's own vocabulary, one term
  per line (`#` comments): extended-property names, run tags, anything
  else that would identify it. Each term (3+ characters, no space, quote or
  backslash) is replaced case-insensitively wherever it appears, as
  `term-<n>`. A term that occurs inside a placeholder, the format tag, an
  endpoint host, URL structure, or a key or path word the scrubber knows
  (`calendar`, `events`, `summary`, `https`, …) is refused, because replacing
  it would corrupt the recording. The list belongs to the capturing
  application, not to this repo.
- Every scrubbed exchange is re-validated as a capture before any file is
  written.

The library API is `scrubCaptureSet(exchanges, { terms })` and
`parseExchange(json)` from `calendar-mocks/scrub`.

## Capture format (`calendar-mocks/exchange/v1`)

One JSON file per HTTP exchange. A recorder writes this; the scrubber reads
it and writes the same format.

```json
{
  "format": "calendar-mocks/exchange/v1",
  "request": {
    "method": "GET",
    "url": "https://www.googleapis.com/calendar/v3/calendars/primary/events?maxResults=250",
    "headers": { "authorization": "Bearer tok-access-0001" },
    "body": null
  },
  "response": {
    "status": 200,
    "headers": { "content-type": "application/json; charset=UTF-8" },
    "body": { "text": "{\"kind\":\"calendar#events\",\"items\":[]}" }
  }
}
```

| Field | Type | Notes |
|---|---|---|
| `format` | `"calendar-mocks/exchange/v1"` | required, exact |
| `request.method` | string | upper-cased on read |
| `request.url` | absolute URL | the full URL as sent, query included |
| `request.headers`, `response.headers` | `{name: string \| string[]}` | names are lower-cased on read; a repeated header is an array |
| `request.body`, `response.body` | `null`, a string, `{"text": string}`, `{"json": any}` or `{"form": {name: string}}` | a recorder writes `{"text": …}` (the body as sent or received, UTF-8); a bare string means the same. The scrubber writes `json` for a JSON content type and `form` for `application/x-www-form-urlencoded`, so the scrubbed diff reads as data |
| `response.status` | integer | |

Binary bodies are not supported (recordings are text). Extra fields are
ignored and not written back.

## What the scrubber does

Structure first: the URL is split into host, path segments, query pairs and
fragment; every text body is tried as JSON, then as a urlencoded form,
whatever its content type says (a token reply sent as `text/plain` still gets
its key rules); Gmail's `raw` MIME is decoded, scrubbed and re-encoded, and
Gmail part bodies (`payload.parts[].body.data`, at any depth) are replaced;
Google's `eid` (base64 of an event id and a calendar id) is rebuilt from its
scrubbed parts; quoted literals in OData `$filter`/`$orderby`/`$expand` values are
scrubbed one by one. Then, per value:

| Real value | Placeholder |
|---|---|
| Address (also `%40`-encoded, any depth) | `user-<n>@calendar-mocks.test`; a Google resource calendar `room-<n>@resource.calendar-mocks.test`; a Google group calendar `cal-<n>@group.calendar-mocks.test` |
| Hostname (in a URL or bare) | `host-<n>.calendar-mocks.test`; the provider endpoint hosts and loopback stay |
| Google event id | `gevt-<n>`, instances `gevt-<n>_<original suffix>` |
| Gmail message / thread id | `gmsg-<n>` / `gthr-<n>` |
| Other Google ids | `gcal-<n>`, `gres-<n>` (`resourceId`), `gchan-<n>`, `gid-<n>` |
| Google subject (21 digits) | `gsub-<n>` |
| Graph item id | `graph-<kind>-<n>`, `kind` from the path (`event`, `calendar`, `message`, …) or the key |
| GUID | `00000000-0000-0000-0000-<n as 12 hex>` |
| `sub` that is neither | `sub-<n>` |
| iCalUID | `<scrubbed event id>@calendar-mocks.test`, or `ical-<n>` (Graph's hex form) |
| Access, refresh, secret, state … | `tok-<kind>-<n>`; any JWT `jwt-<n>` |
| OAuth `code` (query string or form only) | `tok-code-<n>`; a JSON `code` is a provider error code and stays |
| `client_id` | `client-<n>` (a GUID client id becomes a GUID placeholder) |
| Sync / page / delta / skip token | `gsync-<n>`, `gpage-<n>`, `graph-delta-<n>`, `graph-skip-<n>` |
| ETag (non-numeric), `changeKey` | `graph-etag-<n>` / `getag-<n>`, keeping `W/"…"`; numeric Google etags stay |
| Title, subject, body, location, names, snippets | `Event <n>`, `Subject <n>`, `Body <n>`, `Place <n>`, `Name <n>`, `Text <n>` |
| `summaryOverride`, `categories`, error `message`, `error_description`, and any JSON string, query parameter or form field with whitespace under a key no rule owns (time zones, scopes and `*Type`/`*format` keys excepted) | `Text <n>` |
| Display name in an address header (`From`/`To`/`Cc`/… in MIME and Gmail `payload.headers`) | `Name <n>`, keeping the `<address>` (scrubbed) and any quotes |
| Gmail part body (`body.data`) | base64url of `Body <n>` |
| OData literal (`subject eq '…'`) | spaced text `Text <n>`; an id or address by shape; dates and numbers stay |
| Push-channel headers `x-goog-channel-token`, `x-goog-resource-id`, `x-goog-channel-id` (requests and responses) | `tok-channel-token-<n>`, `gres-<n>`, `gchan-<n>` |
| Extended-property name / value (Google `extendedProperties`, Graph `singleValueExtendedProperties`, `privateExtendedProperty=` queries) | `xprop-<n>` / `xval-<n>` |
| Bracketed tag (`[word]`) in any string | `[tag-<n>]` |
| A `--terms` term | `term-<n>` |

`Authorization` keeps its scheme with the credential replaced; `Cookie` and
`Set-Cookie` are dropped. Field names, enum values, timestamps, time zones,
colour ids and numbers stay as recorded. Counters are per placeholder class
and count from `0001` within a set.

## Limits

- A value the rules don't recognise under a key they don't know is kept.
  That is why a human reviews every scrubbed diff and the release leak guard
  (`scrub-check`) runs on every PR that adds a recording.
- A MIME body and a Gmail part body are replaced whole (`Body <n>`), so
  multipart structure inside them is not kept. Plain-text bodies that are
  neither JSON, a form nor MIME get the shape rules only.
- The mapping is per capture set: two sets scrubbed separately reuse the
  same placeholders for different real values.
