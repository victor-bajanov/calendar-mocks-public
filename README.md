# calendar-mocks

Stateful fakes of Google Calendar, Gmail and Google OAuth, and Microsoft
Graph (calendar, mail, directory) and Entra, for local end-to-end tests of
software that integrates with them.

The fake is one in-memory store behind a pure `handle(Request): Response`
function, so it can be called in-process (passed as `fetch` to a client, or
wired into an outbound request router) or served on a local port. It is
runtime-neutral and runs on plain Node.

Status: early (`0.x`). Provider modules, each documented in its own README,
with the registered name that quirk scopes, the journal and errors use:

- Google: OAuth `google.oauth` (`src/google/oauth/`; also the OIDC
  `openidconnect.googleapis.com/v1/userinfo`), Calendar events, free/busy
  and calendar list `google.calendar` (`src/google/calendar/`), Gmail
  `google.gmail` (`src/google/gmail/`; on `gmail.googleapis.com` and the
  `www.googleapis.com` alias), push channels `google.channels`
  (`src/google/channels/`), sharing `google.sharing`
  (`src/google/sharing/`) and meeting attendees `google.attendees`
  (`src/google/attendees/`).
- Microsoft: Entra `entra` (`src/microsoft/entra/`), Graph calendar
  `graph-calendar` (`src/microsoft/graph-calendar/`), Graph mail
  `graph-mail` (`src/microsoft/graph-mail/`), change-notification
  subscriptions `graph-subscriptions` (`src/microsoft/subscriptions/`),
  sharing and directory `graph-directory` (`src/microsoft/directory/`) and
  meeting attendees `graph-attendees` (`src/microsoft/attendees/`).
- Extras: Turnstile `turnstile` and SMTP2GO `smtp2go` (`src/extras/`,
  below).

See `CHANGELOG.md`.

## Use

The package ships TypeScript source (its `exports` point at `src/`), so it
needs a TypeScript-aware loader such as `tsx` or vitest. There is no build
step.

```ts
import { createFake, DEFAULT_MODULES } from "calendar-mocks";

const fake = createFake({
  seed: "run-1",                        // deterministic ids
  clock: { startAt: "2026-01-06T10:00:00Z" }, // virtual clock, still ticks
  modules: DEFAULT_MODULES,             // every provider module (or ALL_MODULES, or your own list)
  outbound: fetch,                      // how the fake calls out (webhooks); default: refuse
});

await fake.handle(request, { caller: "app" }); // Request -> Response
const client = fake.fetcher("tester");  // or pass fake.fetch as a client's fetch
// A server exposing upstream hosts under /<host>/... of its own origin:
await fake.handle(request, { caller: "tester", linkBase: "http://127.0.0.1:8788" });
// The control plane needs an explicit grant (loopback only, JSON bodies):
await fake.handle(controlRequest, { allowControl: true, remoteAddress: "127.0.0.1" });
```

### Core

- **Store**: a directory of tenants and accounts shared by every provider
  (accounts keyed `<provider>:<address>`; change an address only with
  `renameAccount`, which re-keys), plus one named state slot per module.
  The whole store dumps to JSON and loads back. **Key module state about
  an account by `accountRef(account)`** (`<provider>:<subject>`, resolved
  with `directory.findByRef`), never by `account.key` or the address: a
  rename changes those and leaves the ref alone, so nothing goes stale and
  no rename hook is needed.
- **Clock**: real time plus an offset. `now()` is the fake's only time
  source; jumps are explicit (`advance`, `setInstant`) and listeners hear
  about them.
- **Ids**: deterministic per (seed, namespace, counter), so the same seed
  and request sequence give the same ids.
- **Journal**: every request the fake answers (`inbound`) and every call it
  makes (`outbound`), with both bodies, the caller and the virtual time.
- **Strict by default**: an endpoint no module registered, a query
  parameter the matched route doesn't declare (`query`), or a significant
  request header it doesn't declare (`headers`; `Prefer`, `If-Match`,
  `If-None-Match`, `X-HTTP-Method-Override`, `Range`, plus any a module adds)
  is `501 {"error":"fake_unimplemented", "what": …}`. Handlers throw
  `FakeUnimplementedError` (or call `assertKnownFields`) for body fields they
  don't model. Gate a run on `GET /__fake/journal?fault=true` being empty
  (501s, handler crashes, failed outbound calls).
- **Links**: handlers build every URL they hand back (page, delta, location
  links) with `ctx.link(upstreamUrl)`, so links follow the origin the request
  was served on (`linkBase`).

### Modules

A provider module is a name and a `setup(ctx)` function. Everything it
contributes goes through `ctx`, so modules live in their own directories
and never share a file:

```ts
import { defineModule, json } from "calendar-mocks";

export const things = defineModule({
  name: "things",
  setup(ctx) {
    const state = ctx.state("items", { init: () => ({ items: [] as string[] }) });
    ctx.route({
      name: "things.list",
      method: "GET",
      host: "api.example.test",
      path: "/v1/users/:user/things",
      query: ["pageToken"],            // anything else is a 501
      handler: ({ params }) => json({ user: params.user, items: state.get().items }),
    });
  },
});
```

`ctx` also offers `seedSection` (a key of the seed body), `control` (a
`/__fake/*` call), `outbox` (a source for `GET /__fake/outbox`), `intercept`
(wraps every matched request: the hook for injected faults), `outbound`,
`onReset`, `onLoad`, `onAccountDelete`, `significantHeader`, `subjectGenerator`, `shared` (one
instance per fake of a shared service, below), and the shared
`clock`, `ids`, `directory`, `journal` and `signIn`. A route, slot, control
path, seed section or outbox claimed twice fails at construction.

A seed is all or nothing, and its rollback restores the store only. So a
seed handler mutates its state slots and nothing else: other side effects go
in `afterCommit` (its second argument), which runs once every section has
succeeded, and state derived outside slots is rebuilt in `onLoad`, which runs
after every load (rollback or snapshot import).

**Module lists.** `DEFAULT_MODULES` is every provider module above, in an
order that respects each README's "mount after" (identity, then the
calendar, then what builds on it). `EXTRA_MODULES` is the extras below, and
`ALL_MODULES` is both, defaults first. `DEFAULT_MODULES` ends with
`quirkProfiles` (registered as `quirk-profiles`), which defines the named
quirk profiles (below) and nothing else. Each uses the module's default
options; for others (e.g. `createEntraModule({graphPermissions})`) build
your own list from the named exports.

### Recurring events

Both calendars model the recurring events most clients meet: daily and
weekly series, expanded in the series' own time zone (a 09:00 meeting stays
at 09:00 local across a DST change), by one shared engine
(`src/shared/recurrence.ts`, no dependencies).

- **Rules**: `FREQ=DAILY` or `FREQ=WEEKLY` (Graph: `daily`, `weekly`
  patterns), `INTERVAL`, weekly `BYDAY` (`daysOfWeek`) and `WKST`
  (`firstDayOfWeek`), `COUNT` (`numbered`) or `UNTIL` (`endDate`), or no
  end; Google `EXDATE` lines.
- **Google**: a master with `recurrence` (needs `start.timeZone` when
  timed); `singleEvents=true` lists instances
  (`<masterId>_<YYYYMMDDTHHMMSSZ>`, `recurringEventId`,
  `originalStartTime`), `singleEvents=false` the master; an instance can be
  read, patched (an exception) and deleted (a cancelled instance), and an
  incremental sync reports each.
- **Graph**: a `seriesMaster` with a `patternedRecurrence` (start in UTC or
  an IANA zone); `calendarView` and its delta show `occurrence`s and
  `exception`s, never the master; an occurrence can be read, patched and
  deleted, and a delta round reports each, and every occurrence a series
  edit changes.
- Both: free/busy (`freeBusy`, `getSchedule`) counts every occurrence;
  paging counts occurrences; attendee copies follow a series and its single
  occurrences' changes.

Not modelled (a 501): monthly and yearly rules, `BYDAY` ordinals,
`BYSETPOS` and the other `BY*` parts, `RDATE`/`EXRULE`, a first occurrence
that isn't one of its rule's, Graph `instances` and `cancelledOccurrences`,
Windows zone names, expanding an endless series without an end to the
window, and moving or reshaping a series that has changed or cancelled
instances. The details per provider are in the calendar modules' READMEs.

### Extras modules (optional, `src/extras/`)

Two small modules for services a system under test calls besides the
calendar providers. Neither is in `DEFAULT_MODULES`; mount them with
`ALL_MODULES` (or `EXTRA_MODULES`, or one by one:
`createFake({ modules: [...DEFAULT_MODULES, turnstile] })`), or start the
server with `--extras`.

- `turnstile`: Cloudflare Turnstile `POST
  challenges.cloudflare.com/turnstile/v0/siteverify` (form, multipart or
  JSON; `secret`, `response`, `remoteip`, `idempotency_key`). Cloudflare's
  test secrets (`TURNSTILE_TEST_SECRETS`: always-pass, always-fail,
  token-already-spent) need no seed, ignore the token and answer with
  `metadata.result_with_testing_key` (always-pass reports
  `hostname: "example.com"`). Any other secret is seeded (`turnstile:
  {secrets: [{secret, hostname}]}`) and accepts only tokens minted with
  `POST /__fake/turnstile/tokens` (`{secret, hostname?, action?, cdata?}`):
  single use, 300 s, an idempotent retry with the same `idempotency_key`;
  it refuses the dummy token `XXXX.DUMMY.TOKEN.XXXX`. Outbox `turnstile`
  lists every verification.
- `smtp2go`: SMTP2GO `POST api.smtp2go.com/v3/email/send` (JSON; key in
  `X-Smtp2go-Api-Key` or `api_key`; `sender`, `to`, `cc`, `bcc`, `subject`,
  `text_body`, `html_body`, `custom_headers`, `attachments`). Seed
  `smtp2go: {apiKeys: [...]}`. Answers `200 {request_id, data: {succeeded,
  failed, failures, email_id}}`; a malformed recipient counts as failed. Each
  recipient that is a fake account (any provider) gets an Inbox copy in the
  shared mailboxes; there is no Sent copy, as SMTP2GO is a third-party
  sender. A bad key is `401` `E_ApiResponseCodes.API_KEY_INVALID`, a bad
  payload `400` `E_ApiResponseCodes.NON_VALIDATING_IN_PAYLOAD` with
  `field_validation_errors` (SMTP2GO documents neither, so both follow its
  error envelope). Outbox `smtp2go` journals every accepted send.

### Control plane (`/__fake/*`, loopback only)

Fails closed. Served only when the request was handed over with
`allowControl: true` (the standalone server's loopback control port, or an
in-process host), the request URL's host is loopback, and the peer, when
known, is loopback. Mutating calls need `content-type: application/json`
(415 otherwise), so a browser's simple cross-origin POST can't drive it.
Never journaled.

| Call | Does |
|---|---|
| `POST /__fake/reset` | empties store, journal and next sign-in; restarts ids (`{seed?}`); keeps the clock |
| `POST /__fake/seed` | `{tenants, accounts, <module sections>}`; all or nothing |
| `GET`/`POST /__fake/clock` | read; `{instant}` or `{advanceMs}` |
| `GET`/`PUT /__fake/next-sign-in` | `{address, provider?}` or `{address: null}`; one-shot |
| `POST /__fake/accounts/delete` | `{address, provider?}` (`provider` needed when the address has accounts on both): runs each module's `onAccountDelete` hook (Entra drops the account's consents; Google attendees cancels the meetings it organised, so guests' copies sync as `cancelled`), then removes that account from the directory and every slot entry keyed by its subject, `<provider>:<subject>` ref or directory key, or naming one of them in a field of its own (its tokens, grants, calendars, mail, subscriptions); answers `{deleted: <account>}`; all or nothing. The other provider's account at the same address, and the address in other people's events, stay. `400 unknown_account`, `ambiguous_account`, `invalid_account_delete` |
| `GET /__fake/journal` | filters `direction caller method host path pathPrefix module route status unimplemented fault since limit` |
| `GET /__fake/state` | clock and the whole store as JSON |
| `GET /__fake/outbox` | every module outbox, or `?source=` |
| `GET /__fake/routes` | registered data-plane and control routes |
| `GET`/`PUT /__fake/snapshot` | export; import (`?clock=instant\|offset\|keep`, default `instant`) |
| `GET`/`PUT /__fake/quirks` | list available quirks, profiles and the active set; `{profile?, quirks?}` replaces it (`{}` clears) |
| `GET /__fake/webhooks` | subscriptions, pending and finished deliveries, settings |
| `POST /__fake/webhooks/flush` | deliver everything pending now; answers the outcome |
| `PUT /__fake/webhooks/config` | `{delayMs?, maxAttempts?, retryDelayMs?}` |
| `POST /__fake/google/oauth/grants` | `google.oauth`: `{address, clientId, scopes, accessType?}` mints tokens without the redirect (see its README) |
| `PUT /__fake/google/oauth/consent` | `google.oauth`: `{address, deniedScopes?, denyConsent?}` |
| `POST /__fake/google/oauth/revoke-grants` | `google.oauth`: `{address?}` → `{revoked}` |
| `POST /__fake/google/oauth/expire-access-tokens` | `google.oauth`: `{address?}` → `{expired}` |
| `POST /__fake/entra/revoke` | `entra`: `{address, clientId?}` revokes the account's grant for one app or every app |
| `POST /__fake/graph/subscriptions/lifecycle` | `graph-subscriptions`: `{id, event}` queues a lifecycle notification |
| `POST /__fake/turnstile/tokens` | `turnstile` (extras): `{secret, hostname?, action?, cdata?}` mints a token |

Anything else under `/__fake/` is a 501 until a module registers it. The
quirk and webhook calls exist once a module uses those primitives.

### Shared primitives

Provider modules build on these instead of each growing their own, so the
Google and Microsoft modules behave alike where the providers do. The
shared ones are one instance per fake, reached through `ctx.shared(key,
factory)`: the first call creates the service under its own name (its
slots are `<key>.*`), later calls from any module get the same instance.

- **Change log** (`createChangeLog(ctx, name, {retain?})`): a monotonic
  change sequence per collection, in the module's own slot. `record(c, id,
  kind)` on every create, update and delete; `token(c, context?)` mints a
  sync token; `changesSince(c, token)` returns the latest change per id.
  `sync({collection, syncToken?, pageToken?, pageSize, context?, list, get,
  id, sortKey?})` serves one page of a full or incremental round (Google
  `pageToken`/`nextSyncToken`, Graph `$skiptoken`/`$deltatoken`): the sync
  point is pinned at the first page, the sync token comes on the last, and
  deletions and items that left the round's context come back as
  `removed` (Google cancelled items, Graph `@removed`). Full rounds page
  by cursor (sort key, then id), so a change between pages never skips an
  unchanged item. A token it can't serve throws `SyncTokenError` with a
  `reason` (`malformed`, `foreign`, `invalidated`, `expired`): answer it
  as the provider's 410. A bad page token throws `PageTokenError`. Tokens
  are self-contained base64url JSON (`encodeToken`/`decodeToken`), so
  snapshots keep them valid; each carries a link of a hash chain over the
  collection's history, so a token from another history (before a reset,
  another snapshot, an `invalidate`) is refused rather than answered with
  a wrong delta. Reading an untouched collection changes nothing.
- **Mailboxes** (`mailboxes(ctx)`, shared): per-account messages in
  folders (`sent`, `inbox`, ...) with parsed addresses, headers, bodies
  and base64 attachments. `send` files the sender's copy in Sent and
  delivers a copy to every recipient that is a fake account, on any
  provider (bcc hidden from recipients, replies threaded by
  `inReplyTo`); `configureProvider(provider, {id, selfDelivery})` sets
  each provider's id format and whether mail to yourself is one message
  (Gmail) or two copies (Graph). `search(owner, query)` answers neutral
  criteria (folder, from, to/cc/bcc, subject, text, after/before on the
  sent or received time, attachment, label, unread, `where`) newest
  first; the modules translate Gmail `q=` and Graph `$filter`. Outbox
  `mail` lists sent mail.
- **Webhook dispatcher** (`webhooks(ctx)`, shared): subscriptions in a
  neutral form (id, owner ref, resource key, address, expiry on the fake
  clock, provider `meta`) and a delivery queue. `notify(resource, build,
  {coalesce?, label?})` queues the request `build` makes for each live
  subscription; `enqueue` queues a one-off. Deliveries go through
  `ctx.outbound` after a real-time delay (default 100 ms, unaffected by
  clock jumps); 5xx, 429 and transport failures are retried up to
  `maxAttempts`, other statuses fail at once, and a delivery whose
  subscription is gone or expired is skipped. Outbox `webhooks` lists
  finished deliveries. Quirks `webhook_drop`, `webhook_duplicate`,
  `webhook_delay {ms}`, `webhook_reorder` (newest first: ahead of every
  pending delivery, sent at once unless `webhook_delay` applies) and
  `webhook_burst {size, maxHoldMs?}` (held back, then released together
  once `size` of one subscription's are waiting; never held past
  `maxHoldMs`, default 30 s real time, and released at once when the burst
  no longer applies; a flush still delivers them).
- **Quirks** (`quirks(ctx)`, shared; a view bound to the calling module):
  `define({name, description, cites, params?, intercept?})`,
  `defineProfile(name, activations)`, `resolveAccounts(fn)` (so account
  scopes can match this module's requests), `set({profile?, quirks?})`,
  and `check(name, {account, route, caller})` for switches the module asks
  about. A name is a behaviour: each module may define its own
  implementation of it (one per name and module). Enabling a name enables
  it in every module that defines it, each intercept running only on its
  own module's routes; params are validated by every applicable module.
  An activation is `{name, params?, scope?: {modules?, accounts?, routes?,
  callers?}, times?}`; routes are `<module>/<route>` globs, accounts are
  addresses or refs. An intercepting quirk can answer instead of the
  handler or alter its response. The default profile is empty
  (well-behaved and instant). Active quirks are run configuration: reset
  and snapshot import keep them.

  Quirks the provider modules define (`GET /__fake/quirks` lists them,
  with what each cites):

  | Quirk | Modules |
  |---|---|
  | `sharing_propagation_delay {ms?, calls?}` | `google.sharing`, `graph-directory` |
  | `revocation_lag {ms?, calls?}` | `google.sharing` |
  | `exchange_freebusy_stuck` | `graph-directory` |
  | `subscription_refused {status?, code?}`, alias `graph_subscription_refused` | `graph-subscriptions` |
  | `refresh_invalid_grant`, `refresh_interaction_required` | `google.oauth`, `entra` |
  | `partial_scope_grant {scopes}` | `google.oauth`, `entra` |
  | `rsvp_kept_on_time_change` (the opposite of the default reset to `needsAction` on a move; the original catalogue's `rsvp_reset_on_move` names that default) | `google.attendees` |
  | `sync_token_gone` | `google.calendar`, `graph-calendar` |
  | `throttle {status?, reason? (Google), retry_after?, n?, every?}` | `google.calendar`, `graph-calendar`, `graph-directory`, `graph-attendees` |
  | `calendar_write_rejected {status?, reason?/code?, message?}` | `google.calendar`, `graph-calendar` |
  | `msa_no_teams {code?, message?}` | `graph-calendar` |
  | `graph_no_delete_notifications` | `graph-subscriptions` |
  | `unverified_email_claim` | `entra` |
  | `send_as_unverified` | `google.gmail` |
  | `push_https_only` | `google.channels` |
  | `hold_until_n {n, maxHoldMs?}` (calendar reads, i.e. any GET plus Google `freeBusy` and Graph `getSchedule`, answered only once `n` are waiting, or after `maxHoldMs` real ms, default 5000; writes pass through; `n` counts per module, so a `graph-calendar` read and a `graph-directory` `getSchedule` never complete each other's group) | `google.calendar`, `graph-calendar`, `graph-directory` |
  | `webhook_drop`, `webhook_duplicate`, `webhook_delay {ms}`, `webhook_reorder`, `webhook_burst {size, maxHoldMs?}` | `webhooks` (every Google channel and Graph subscription) |

  Graph attendees has no runtime counterpart to `rsvp_kept_on_time_change`:
  its reset of responses on a time change is the module option
  `createGraphAttendeesModule({resetResponsesOnMove: false})`, fixed at
  construction.
- **Snapshots** (`fake.exportSnapshot()`, `fake.importSnapshot(doc,
  {clock?})`): a versioned document (`format: "calendar-mocks/snapshot"`,
  `version: 1`) with the store, every slot (so subscriptions, pending
  deliveries and mail) and the clock. Import is all or nothing: it
  refuses another format or version, a malformed document, an unknown
  slot or a slot that fails to restore before changing anything (slots
  are restored into a staging copy first, `Store.prepareLoad`), then sets
  the clock (default: the snapshot's instant), swaps the store in, runs
  `onLoad` hooks (one that throws puts everything back and answers 400,
  even when a hook also refuses the restored state), and clears a
  pending next sign-in; it keeps quirks, dispatcher settings and the
  journal.

### Quirk profiles

A **profile** is a named set of activations (`quirkProfiles`, in
`DEFAULT_MODULES`), applied with `PUT /__fake/quirks {"profile": "<name>",
"quirks": [...]}` (explicit quirks on top; `{}` clears both),
`applyQuirkProfile(fake, name)` right after `createFake`, or `npm run serve
-- --quirk-profile <name>`. The active profile survives reset and snapshot
import, like any quirk.

| Profile | Quirks |
|---|---|
| `default` | none: well-behaved and instant |
| `realistic` | `sharing_propagation_delay {calls: 2}`, `webhook_delay {ms: 500}`, `webhook_duplicate` (`times: 2`) |
| `hostile` | `throttle {status: 429, n: 1, every: 4, retry_after: 1}`, `throttle {status: 503, n: 1, every: 9, retry_after: 1}`, `webhook_drop` (`times: 3`) |

Profiles are built from quirk names, checked when applied: a profile naming
a quirk no mounted module defines is refused with `400 invalid_quirks`
(`unknown quirk "<name>"`), and nothing changes.

### Outbound router

Point everything the system under test sends at a fail-closed router:
mapped upstream hosts go to the fake, everything else is refused with
`599 {"error":"local_e2e_outbound_refused","host":…}` and reported to
`onRefuse` (default: one JSON line on stderr). It never calls the network.

```ts
import { createOutboundRouter, miniflareOutboundService } from "calendar-mocks";

const router = createOutboundRouter({
  hosts: { "api.example.test": fake },   // or a Map; host or host:port
  caller: "app",                         // journal label (default "app")
  onRefuse: (r) => log(r),               // {host, method, url, reason}
});
await router(request);                   // Request -> Response

// Miniflare: set it on every worker, or that worker's fetches go out.
// Pass Miniflare's own Response class as the wrapper so the config typechecks.
import { Miniflare, Response as MfResponse } from "miniflare";
new Miniflare({ workers: [{ /* … */
  outboundService: miniflareOutboundService(router, (r) => new MfResponse(r.body, r)),
}] });
```

Refused: a host not in the map (a non-default port is another host), any
IP literal (loopback too), and any scheme but `https:`, except plain
`http:` to a mapped loopback name (`localhost:9000`), and a request no
standard `Request` takes (credentials in the URL, CONNECT, TRACE:
`invalid_request`). Redirects come back
to the caller unfollowed, so each hop goes through the router again. The
fake gets `allowControl: false`: the system under test never reaches
`/__fake`.

### Standalone server

```bash
npm run serve -- --port 8788 [--host 127.0.0.1] [--seed run-1] [--extras] [--quirk-profile realistic]
# prints {"event":"listening","origin":"http://127.0.0.1:8788"}
```

or in-process: `const s = await serve({ fake, port: 0 })` (`s.origin`,
`s.close()`). It binds loopback only. An upstream host is served under a
path prefix of the server's own origin, `<origin>/<host><path>` for
`https://<host><path>`, and the fake's links point back at that origin.
`/__fake/*` is the control plane, granted with the socket's real peer
address; the `Host` header must be loopback too. The CLI's fake mounts
`DEFAULT_MODULES` (`ALL_MODULES` with `--extras`) and has no outbound transport (webhook calls fail
closed); `--quirk-profile` applies a named quirk profile before it reports
listening (an unknown one exits 2); embed `serve()` with your own `createFake` to change either. The
CLI runs the TypeScript source on Node's built-in type stripping (Node
22.18 or later), from a checkout of this repo.

## Develop

```bash
npm ci
npm run typecheck
npm test
```

Node 22.18 or later (type stripping on by default).

## Recordings

`npm run scrub -- --in <raw capture dir> --out recordings/<set>` rewrites
captured provider traffic into placeholders (addresses, ids, tokens, hosts,
titles and free text) before anything is committed. The capture format and
the placeholders are in `src/scrub/README.md`.

## Licence

MIT. See `LICENSE`.
