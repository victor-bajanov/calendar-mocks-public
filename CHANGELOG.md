# Changelog

All notable changes to this package. Versions follow semver, `0.x` for now:
a new endpoint, quirk or control-plane call is a patch; a change to default
(no-quirk) behaviour or to the snapshot format is a minor and is marked
**behaviour change**.

## v0.1.0

First public release.

- Recurring events, on both calendars: daily and weekly series (`INTERVAL`,
  weekly `BYDAY`/`daysOfWeek` and `WKST`/`firstDayOfWeek`, `COUNT`/`numbered`,
  `UNTIL`/`endDate` or no end), expanded in the series' own zone so the
  wall-clock time holds across DST (`src/shared/recurrence.ts`, no
  dependencies). Google: `recurrence` on insert, patch, update and seed
  (`RRULE` plus `EXDATE`), instances under `singleEvents=true`
  (`<masterId>_<YYYYMMDDTHHMMSSZ>`, `recurringEventId`,
  `originalStartTime`), the master under `singleEvents=false`, get, patch
  and delete of one instance (an exception, a cancelled instance), and
  incremental sync reporting each. Graph: `recurrence` (a
  `patternedRecurrence`) on create, patch and seed, `seriesMaster`
  rendering, `occurrence`s and `exception`s in `calendarView` and its delta
  (including every occurrence a series edit changes), and get, patch and
  delete of one occurrence. Both: free/busy (`freeBusy`, `getSchedule`,
  whose `isRecurring`/`isException` now follow the item) counts every
  occurrence, paging counts occurrences, and attendee copies follow a series
  and its single occurrences' changes. Monthly and yearly rules, `RDATE`,
  `EXRULE`, `BYSETPOS` and the other `BY*` parts stay 501, as does moving
  or reshaping (or, on Graph, un-recurring) a series that has stored
  exceptions or cancelled instances.
- Graph event writes take an IANA `timeZone` on `start`/`end` (the wall
  time read in it; `originalStartTimeZone`/`originalEndTimeZone` name it).
  Windows zone names stay 501.
- The `graph-directory` `throttle` quirk's description (`GET /__fake/quirks`)
  now names `GET …/calendar` among the routes it covers; it always covered
  it. READMEs reconciled with the code: the control-plane table lists the
  module control calls, the module list gives each module's registered
  name, the Gmail `www.googleapis.com` alias and the OIDC userinfo route,
  the `hostile` profile shows `retry_after: 1`, the channels README lists
  `webhook_reorder` and `webhook_burst`, the calendar and directory READMEs
  document `hold_until_n`, and Graph's reset of responses on a move is
  noted as a module option rather than a quirk.
- `POST /__fake/accounts/delete {address, provider?}` (control plane):
  deletes one provider account, its directory entry and every slot entry
  keyed by or naming its subject or ref (tokens, grants, calendars, mail),
  all or nothing; answers `{deleted}`. A twin seeded later at the same
  address starts empty. Modules clean up what the generic purge can't see
  in a new `ctx.onAccountDelete(account)` hook: Entra drops the account's
  consents; Google attendees cancels every meeting the account organised,
  so each guest's copy reaches their incremental sync as `cancelled`.
- Quirk `hold_until_n {n, maxHoldMs?}` (`google.calendar`,
  `graph-calendar`, `graph-directory`): calendar reads (any GET, Google
  `freeBusy`, Graph `getSchedule`) are answered only once `n` matching
  reads are waiting, or after `maxHoldMs` real ms (default 5000), so
  concurrent readers are certain to overlap. `n` counts per module.
- **Behaviour change.** Graph: a mailbox whose primary SMTP address
  (`attributes.mail`) differs from its UPN sends from the SMTP address
  (`from`, `sender`, and a delegate's Send As) and is named by it as an
  event's `organizer`; sign-in and `userPrincipalName` keep the UPN. The
  directory's `mail` keeps its case (matching ignores it; mail addresses
  are stored lowercased, as before).
- **Behaviour change.** Entra: `POST /__fake/entra/revoke` also voids the
  account's codes issued before it and not yet redeemed (`invalid_grant`
  AADSTS50173).
- **Behaviour change.** Google OAuth: `grant_type=client_credentials` is
  `400 unsupported_grant_type`, as on Google, not a 501; a 403
  `ACCESS_TOKEN_SCOPE_INSUFFICIENT` ErrorInfo carries `metadata`
  `{service, method}` (`calendar-json.googleapis.com` /
  `calendar.v3.Events.List`, `gmail.googleapis.com` /
  `caribou.api.proto.MailboxService.SendMessage`; the service alone for
  calls the fake doesn't map).
- Fix: a seed or snapshot import whose rollback hits an `onLoad` hook that
  also refuses the restored state answered 500; it now answers its own 400
  (every hook still runs on the restored state).
- Scrubber: a spaced value under an unknown query parameter or form field
  is free text (`Text <n>`), as in JSON; `$expand` literals are scrubbed
  like `$filter`'s.
- Release leak guard: the consumer's name is a leak in every shipped file;
  the quirk and profile tests share a consumer word list that doesn't
  spell it.

- **Behaviour change.** Google sharing: a private or confidential event
  hidden from a viewer without private access keeps `visibility`, as
  Google's does, so a client can show it as "Busy".
- Quirks, batch 1: `sharing_propagation_delay {ms?, calls?}` on Graph
  `calendarPermissions` too (a new or raised user entry reaches the
  grantee's event reads and `getSchedule` only once it settles);
  `refresh_invalid_grant` and `refresh_interaction_required` on the Google
  token endpoint (`invalid_grant`; reauth `invalid_rapt`) and Entra's
  (AADSTS50173; `interaction_required` AADSTS50076);
  `partial_scope_grant {scopes}` on both consent pages (the code, token
  response, id_token and userinfo lack the withheld scopes);
  `webhook_reorder` and `webhook_burst {size, maxHoldMs?}` (per
  subscription, never held past `maxHoldMs`, default 30 s) for every
  Google channel and Graph subscription; `graph_subscription_refused`, an alias of
  `subscription_refused`. The README lists every provider quirk.
  Webhook deliveries gain an optional `held` field (pending only).
- Quirks, batch 2: `sync_token_gone` (Google `410 fullSyncRequired` on a
  sync token, Graph `410 SyncStateNotFound` on a delta token), `throttle
  {status?, reason?, retry_after?, n?, every?}` (bursts with `Retry-After`:
  Google 429/403 with a `usageLimits` reason or 503 `backendError`; Graph 429
  `TooManyRequests` or 503 `ServiceNotAvailable` on the calendar, getSchedule
  and directory, and attendee-response routes), `calendar_write_rejected` (a
  400/422 refusal of an event create on both calendars), `msa_no_teams` (an
  online-meeting create refused in a personal Microsoft mailbox),
  `graph_no_delete_notifications` (`graph-subscriptions`),
  `unverified_email_claim` (`entra`: `email` without `xms_edov`) and
  `send_as_unverified` (`google.gmail`: accepted aliases read as pending and
  the From is rewritten). The catalogue's `rsvp_reset_on_move` is the
  default; its switch stays `rsvp_kept_on_time_change`.
- Quirk profiles: `quirkProfiles` (mounted last in `DEFAULT_MODULES`)
  defines `realistic` and `hostile` (`QUIRK_PROFILES`); apply one with `PUT
  /__fake/quirks {"profile": …}`, `applyQuirkProfile(fake, name)` or `npm
  run serve -- --quirk-profile <name>`. A profile naming a quirk no mounted
  module defines is refused when applied.
- Module lists: `DEFAULT_MODULES` (every Google and Microsoft provider
  module, in mount order), `EXTRA_MODULES` (`smtp2go`, `turnstile`) and
  `ALL_MODULES` (both). `npm run serve` mounts `DEFAULT_MODULES`, and
  `ALL_MODULES` with the new `--extras` flag.
- Fix: `npm run serve` failed to start once the Graph mail module was
  mounted (a TypeScript parameter property, which Node's type stripping
  refuses). `tsconfig.json` now sets `erasableSyntaxOnly`, so typecheck
  catches that syntax.
- Graph meeting attendees module (`graphAttendees`): a copy of a meeting in
  each Microsoft attendee's mailbox, linked by `iCalUId` and kept in step
  with the organiser's event; `accept`, `tentativelyAccept`, `decline` and
  `cancel`; each answer shown on the organiser's `attendees[].status`. Reads
  of another mailbox's private items through `graph-directory` are masked
  to time and free/busy unless the reader has private access
  (`maskGraphPrivateEvent`). See `src/microsoft/attendees/README.md`.
- Google Calendar attendees module (`googleAttendees`): copies of a meeting
  on Google guests' primary calendars (same `id` and `iCalUID`, per-copy
  colour, private properties and transparency), RSVP by patching the
  guest's own entry, removal and cancellation, `sendUpdates` notifications
  in an outbox, change log and pushes on every calendar touched; quirk
  `rsvp_kept_on_time_change`. See `src/google/attendees/README.md`.
- Google Calendar sharing module (`googleSharing`): ACL list, get, insert,
  update, patch and delete (`user`, `domain`, `default` scopes, Google's
  roles), calendar-list insert and delete; events, `freeBusy` and the
  calendar list follow the ACL (delegated access); quirks
  `sharing_propagation_delay` and `revocation_lag`. See `src/google/sharing/README.md`.
- Graph sharing and directory module (`graphDirectory`):
  `calendarPermissions` (My Organization, Anonymous and user entries,
  Exchange roles), the default calendar and `/me/calendars`,
  `getSchedule` (availability view and schedule items), `/users` and
  `/users/{id | UPN}`; quirk `exchange_freebusy_stuck`. See
  `src/microsoft/directory/README.md`.
- Graph subscriptions module (`graphSubscriptions`): create, get, renew and
  delete change-notification subscriptions on Outlook events, the
  validation handshake, `created`/`updated`/`deleted` notifications with
  `clientState` through the webhook dispatcher, expiry on the fake clock.
  See `src/microsoft/subscriptions/README.md`.
- Google Calendar push channels module (`googleChannels`): `events/watch`
  and `channels/stop`, a `sync` push on creation and an `exists` push on
  every change to the watched calendar, expiry on the fake clock; quirk
  `push_https_only`. See `src/google/channels/README.md`.
- Graph calendar module (`graphCalendar`): events list, get, create, patch
  and delete, `calendarView` and `calendarView/delta` (paging, delta links,
  `@removed`, `410 SyncStateNotFound`), REST and immutable ids, `Prefer`,
  `$filter`/`$select`/`$orderby`/`$top`/`$skip`, Teams meetings,
  `transactionId` dedupe, single-value extended properties; the shared
  `graphCalendars` store for other Microsoft modules. See
  `src/microsoft/graph-calendar/README.md`.
- Google Calendar module (`googleCalendar`): events list (time window,
  `singleEvents`, `orderBy`, sync tokens, extended-property filters, `q`,
  `fields`), insert, get, patch, update and delete, `freeBusy`, calendar
  list; Meet conference creation; the shared `googleCalendarData` for other
  Google modules. See `src/google/calendar/README.md`.
- Graph mail module (`graphMail`): `sendMail` (JSON, file attachments),
  Inbox and Sent Items and all-message lists with `$filter`, `$search`,
  `$orderby`, `$select` and paging, get message, attachments; another
  mailbox for a delegate with full access and a `.Shared` scope; mail goes
  through the shared mailboxes. See `src/microsoft/graph-mail/README.md`.
- Gmail module (`gmail`): `messages/send` (raw RFC 822, multipart,
  attachments, From kept only for the account or a verified send-as alias),
  `messages` list with `q` search operators and paging, `messages/{id}`
  (`full`, `metadata`, `minimal`, `raw`), attachments, `settings/sendAs`
  list and get, on `gmail.googleapis.com` and `www.googleapis.com`; mail
  goes through the shared mailboxes; seed section `gmail` (`sendAs`,
  `messages`). See `src/google/gmail/README.md`.
- Extras modules (`src/extras/`), optional imports: `turnstile` (Cloudflare Turnstile
  `siteverify` with the documented test secrets and dummy token, seeded
  secrets, single-use minted tokens via `POST /__fake/turnstile/tokens`,
  idempotent retries) and `smtp2go` (`v3/email/send`, delivered to the
  recipients' Inboxes in the shared mailboxes, outbox journal).
- Google OAuth module (`googleOAuth`): authorize (headless auto-approve by
  `login_hint` or next sign-in), token (code + PKCE, refresh), revoke, v2
  and OIDC userinfo, per-account partial grants; `googleBearer` for other
  Google modules. See `src/google/oauth/README.md`.
- Entra module (`entra`): v2.0 authorize and token for work tenants and MSA,
  rotating refresh tokens (old ones stay valid until expiry or revoke),
  `id_token` claims incl. `tid`, `oid`, `xms_edov`; `POST
  /__fake/entra/revoke`; stateless Graph bearer auth
  (`authenticateGraphRequest`). See `src/microsoft/entra/README.md`.

- Outbound router: `createOutboundRouter({hosts, caller?, onRefuse?})`, a
  fail-closed `Request -> Response` router (unknown hosts, IP literals and
  non-https refused with `599 local_e2e_outbound_refused`; redirects never
  followed; control never granted; an unbuildable request is refused as
  `invalid_request`), and `miniflareOutboundService(router, wrap?)` for
  Miniflare's `outboundService` (`wrap` builds the host's Response class).
- **behaviour change**: `engines.node` is `>=22.18` (type stripping on by
  default); CI tests Node 22.18 and 24.
- Standalone server: `serve({fake, port, host?})` and `npm run serve --
  --port N`; upstream hosts under `/<host><path>` of its own origin, links
  kept on it, `/__fake/*` control with the real peer address; loopback
  binds only.
- Shared primitives for the provider modules: a per-collection change log
  with self-contained, history-chained sync and page tokens and a paged
  full/incremental `sync` helper (cursor-paged full rounds; Google sync
  tokens and 410, Graph delta links and `@removed`); shared mailboxes
  (folders, attachments, cross-provider delivery, threading, neutral
  search); a webhook dispatcher (neutral subscriptions, delayed delivery
  through `ctx.outbound`, retries,
  `webhook_drop`/`webhook_duplicate`/`webhook_delay` quirks,
  `POST /__fake/webhooks/flush`); a quirk framework (named quirks with one
  implementation per name and module, profiles,
  module/account/route/caller scopes, `GET`/`PUT /__fake/quirks`); and
  atomic snapshot export/import (format version 1,
  `GET`/`PUT /__fake/snapshot`). Core additions: `ctx.shared` (one
  service instance per fake), `accountRef` and `Directory.findByRef` (key
  module state by provider and subject, which a rename keeps),
  `Store.slotKeys`, and an all-or-nothing `Store.load` (`prepareLoad`
  stages every slot before committing, which also makes a seed rollback
  atomic).

- Provider-neutral core: `createFake` with a pure `handle(Request)` entry and
  a `fetch` adapter; store (directory of tenants and accounts, per-module
  state slots, JSON dump and load); virtual clock with an offset and explicit
  jumps; deterministic ids; request journal (inbound and outbound); strict
  `501 fake_unimplemented` for unknown endpoints and query parameters; module
  and for undeclared significant request headers; per-request link origin
  (`linkBase`, `ctx.link`); module registration API (`defineModule`) with
  seed `afterCommit` and `onLoad` hooks; account `renameAccount`; journal
  `fault` filter; a fail-closed control plane (explicit `allowControl`,
  loopback only, JSON-only mutations): `reset`, `seed`, `clock`,
  `next-sign-in`, `journal`, `state`, `outbox`, `routes`.

- Package skeleton: TypeScript source exports, MIT licence, typecheck and
  test CI on Node 22 and 24.
- Recording scrubber (`calendar-mocks/scrub`, `npm run scrub`): converts a
  raw capture directory (one JSON file per HTTP exchange, format
  `calendar-mocks/exchange/v1`) into recordings in the placeholder grammar,
  with one deterministic mapping per capture set. See `src/scrub/README.md`.
