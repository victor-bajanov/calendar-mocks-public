/**
 * calendar-mocks entry point: the core, every provider and extras module,
 * the shared services, the outbound router, the standalone server, and the
 * ready-made module lists (DEFAULT_MODULES, EXTRA_MODULES, ALL_MODULES).
 */

/** The package name, for consumers that log which fake served them. */
export const name = "calendar-mocks";

export { createFake, Fake, type FakeOptions, type FetchLike, type HandleContext } from "./core/fake.ts";
export {
  defineModule,
  type ControlContext,
  type ControlHandler,
  type ControlRouteDefinition,
  type FakeModule,
  type Interceptor,
  type ModuleContext,
  type SeedHandler,
  type SeedTools,
} from "./core/module.ts";
export { Clock, toEpochMs, type ClockChange, type ClockListener, type ClockOptions, type Instant } from "./core/clock.ts";
export { ALPHABETS, IdGenerator, type IdGeneratorState, type TokenOptions } from "./core/ids.ts";
export {
  Directory,
  Store,
  type Account,
  type AccountInput,
  type DirectoryState,
  type Json,
  type SlotDefinition,
  type StateHandle,
  type StoreDump,
  type StoreOptions,
  type SubjectGenerator,
  type Tenant,
  type TenantInput,
} from "./core/store.ts";
export { isFault, Journal, type JournalDirection, type JournalEntry, type JournalQuery, type JournalRecord } from "./core/journal.ts";
export { linkBuilder, Router, SIGNIFICANT_HEADERS, type Resolution, type RouteContext, type RouteDefinition, type RouteHandler, type RouteInfo } from "./core/router.ts";
export { NextSignIn } from "./core/signin.ts";
export { isLoopbackAddress, isLoopbackHost } from "./core/control.ts";
export {
  assertKnownFields,
  FakeHttpError,
  FakeUnimplementedError,
  json,
  unimplementedResponse,
  type UnimplementedDetail,
} from "./core/errors.ts";
export {
  createOutboundRouter,
  miniflareOutboundService,
  OUTBOUND_REFUSED_ERROR,
  OUTBOUND_REFUSED_STATUS,
  type OutboundRefusal,
  type OutboundRefusalReason,
  type OutboundRouter,
  type OutboundRouterOptions,
  type OutboundTarget,
  type RequestLike,
} from "./outbound/router.ts";
export { serve, type FakeServer, type ServeOptions, type ServeTarget } from "./server/serve.ts";
export { ALL_MODULES, DEFAULT_MODULES, EXTRA_MODULES } from "./server/default-modules.ts";
export { applyQuirkProfile, QUIRK_PROFILES, quirkProfiles, type QuirkProfile } from "./profiles/index.ts";
export {
  googleBearer,
  googleOAuth,
  GOOGLE_BASIC_SCOPES,
  GOOGLE_MODELLED_SCOPES,
  GOOGLE_OAUTH_HOSTS,
  type GoogleBearerAuth,
  type GoogleBearerIdentity,
  type GoogleBearerOptions,
} from "./google/oauth/index.ts";

// Microsoft: Entra (identity platform v2.0) and the Graph bearer-auth helper.
export {
  authenticateGraphRequest,
  CONSUMER_TENANT_ID,
  createEntraModule,
  ENTRA_LOGIN_HOST,
  entra,
  GRAPH_APP_ID,
  graphError,
  requireGraphScope,
  type EntraApplication,
  type EntraOptions,
  type GraphAuthDeps,
  type GraphPrincipal,
} from "./microsoft/entra/index.ts";

// F2: shared primitives and the core extensions they need.
export { accountRef } from "./core/store.ts";
export { encodeToken, decodeToken } from "./shared/tokens.ts";
export {
  createChangeLog,
  PageTokenError,
  SyncTokenError,
  type Change,
  type ChangeKind,
  type ChangeLog,
  type ChangeLogOptions,
  type ReportedChange,
  type SyncEntry,
  type SyncRequest,
  type SyncResult,
  type SyncTokenReason,
} from "./shared/changelog.ts";
export {
  quirks,
  QuirkConfigError,
  type AccountResolver,
  type ActiveQuirk,
  type QuirkActivation,
  type QuirkConfig,
  type QuirkDefinition,
  type QuirkInfo,
  type QuirkInterceptContext,
  type QuirkMatchContext,
  type Quirks,
  type QuirkScope,
} from "./shared/quirks.ts";
export {
  webhooks,
  type Delivery,
  type DeliverySpec,
  type DeliveryState,
  type DispatcherConfig,
  type EnqueueOptions,
  type FlushResult,
  type NotifyOptions,
  type Subscription,
  type SubscriptionInput,
  type SubscriptionPatch,
  type WebhookDispatcher,
} from "./shared/webhooks.ts";
export {
  INBOX,
  mailboxes,
  SENT,
  type AddressInput,
  type AddressMatch,
  type AttachmentInput,
  type IdKind,
  type MailAddress,
  type MailAttachment,
  type Mailboxes,
  type MailHeader,
  type MailMessage,
  type MailQuery,
  type MessageInput,
  type MessagePatch,
  type ProviderMailConfig,
  type TextMatch,
} from "./shared/mailbox.ts";
export {
  SNAPSHOT_FORMAT,
  SNAPSHOT_VERSION,
  SnapshotError,
  type ImportOptions,
  type Snapshot,
  type SnapshotClockMode,
  type SnapshotErrorCode,
} from "./shared/snapshot.ts";

// Microsoft: Graph mail (sendMail, Sent Items and Inbox, attachments).
export { graphMail, GRAPH_MESSAGE_PROPERTIES, type MailboxGrant } from "./microsoft/graph-mail/index.ts";
// Google: Gmail (messages send/list/get, attachments, sendAs) on the shared mailboxes.
export { gmail, GMAIL_HOSTS, labelIds as gmailLabelIds, type SendAsAlias } from "./google/gmail/index.ts";
// X1: optional extras modules (Turnstile siteverify, SMTP2GO send).
export { TURNSTILE_DUMMY_TOKEN, TURNSTILE_HOST, TURNSTILE_TEST_SECRETS, TURNSTILE_TOKEN_TTL_MS, turnstile } from "./extras/turnstile/index.ts";
export { SMTP2GO_HOST, smtp2go, type Smtp2goSend } from "./extras/smtp2go/index.ts";
// Google Calendar API v3 (G2).
export {
  calendarRoleAtLeast,
  GOOGLE_CALENDAR_DATA,
  GOOGLE_CALENDAR_HOST,
  googleCalendar,
  googleCalendarData,
  renderGoogleEvent,
  type AccessRule,
  type CalendarChange,
  type CalendarRecord,
  type CalendarRole,
  type ChangeListener,
  type GoogleCalendarData,
  type PutOptions,
  type StoredAttendee,
  type StoredConference,
  type StoredEvent,
  type StoredTime,
} from "./google/calendar/index.ts";
// Microsoft: Graph calendar (events, calendarView, delta) and its shared store.
export {
  createGraphCalendarModule,
  graphCalendar,
  graphCalendars,
  GRAPH_CALENDAR_STORE,
  GRAPH_HOST,
  type AccessNeed as GraphCalendarAccessNeed,
  type AccessRule as GraphCalendarAccessRule,
  type GraphCalendarCreateOptions,
  type GraphCalendars,
  type GraphCalendarWrite,
  type GraphCalendarWriteOptions,
  type StoredEvent as GraphStoredEvent,
} from "./microsoft/graph-calendar/index.ts";
// Google Calendar push channels (G4): events.watch, channels.stop, sync and exists pushes.
export { GOOGLE_CHANNEL_DEFAULT_TTL_S, GOOGLE_CHANNEL_MAX_TTL_S, googleChannels } from "./google/channels/index.ts";
// Microsoft: Graph change-notification subscriptions (validation handshake, notifications, renew, delete).
export {
  createGraphSubscriptionsModule,
  graphSubscriptions,
  GRAPH_SUBSCRIPTION_MAX_MINUTES,
  GRAPH_VALIDATION_TIMEOUT_MS,
} from "./microsoft/subscriptions/index.ts";
// Microsoft: Graph sharing and directory (calendarPermissions, getSchedule, calendars, users).
export {
  createGraphDirectoryModule,
  EXCHANGE_FREEBUSY_STUCK,
  GRAPH_ANONYMOUS_PERMISSION_ID,
  GRAPH_CALENDAR_ROLES,
  GRAPH_ORGANIZATION_PERMISSION_ID,
  graphDirectory,
  graphSharing,
  type CalendarLink as GraphCalendarLink,
  type GraphCalendarHolding,
  type GraphCalendarRole,
  type GraphSharing,
  type PermissionView as GraphPermissionView,
} from "./microsoft/directory/index.ts";
// Google Calendar sharing (G5): ACL rules, calendar-list insert and delete, delegated access.
export { googleSharing, GOOGLE_ACL_ROLES, GOOGLE_SHARING_PROPAGATION_QUIRK, GOOGLE_SHARING_REVOCATION_QUIRK, type GoogleAclRole } from "./google/sharing/index.ts";
// Google Calendar attendees (G6): guest copies, RSVP by patch, sendUpdates notifications.
export {
  googleAttendees,
  NOTIFICATIONS_OUTBOX as GOOGLE_ATTENDEE_NOTIFICATIONS_OUTBOX,
  RSVP_KEPT_QUIRK as GOOGLE_RSVP_KEPT_QUIRK,
  type AttendeeNotification as GoogleAttendeeNotification,
  type NotificationKind as GoogleAttendeeNotificationKind,
} from "./google/attendees/index.ts";
// Microsoft: Graph meeting attendees (per-mailbox copies linked by iCalUId, accept/decline/tentative, cancel).
export {
  createGraphAttendeesModule,
  GRAPH_RESPONSE_ACTIONS,
  graphAttendees,
  type GraphAttendeesOptions,
} from "./microsoft/attendees/index.ts";
export { maskPrivate as maskGraphPrivateEvent, PRIVATE_SUBJECT as GRAPH_PRIVATE_SUBJECT } from "./microsoft/directory/index.ts";
export type { ReadView as GraphCalendarReadView } from "./microsoft/graph-calendar/index.ts";
