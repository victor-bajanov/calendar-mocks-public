/**
 * Microsoft Graph meeting attendees (`graph-attendees`): Exchange keeps a
 * copy of a meeting in every attendee's mailbox, linked to the organiser's
 * by `iCalUId`, and the copies follow the organiser's.
 *
 * - The organiser creates an event with attendees: each attendee that is a
 *   Microsoft account of the fake (any tenant, personal ones too) gets a
 *   copy with its own ids, `isOrganizer: false`, the organiser in
 *   `organizer`, `responseStatus.response` `notResponded` and `showAs`
 *   `tentative` (Exchange files a new request tentatively). Other addresses
 *   (a Google account, an unknown one) stay on the organiser's attendee list
 *   only.
 * - The organiser changes the meeting (subject, body, times, location,
 *   sensitivity, attendees): copies follow. A time change resets every
 *   response, on the copies and in the organiser's tracking, as a new
 *   request does (`resetResponsesOnMove`). A removed attendee's copy, and
 *   every copy when the organiser deletes or cancels, becomes
 *   `isCancelled: true` with "Canceled: " before its subject, and stays on
 *   the attendee's calendar until they delete it.
 * - `POST …/events/{id}/accept | tentativelyAccept | decline`
 *   (`{comment?, sendResponse?}`, `202`) on an attendee's copy sets its
 *   `responseStatus` (and `showAs`: the organiser's on accept, `tentative`
 *   on tentative); a decline removes the copy from the attendee's calendar.
 *   With `sendResponse` (default true) the organiser's `attendees[].status`
 *   follows; without it the organiser hears nothing.
 * - `POST …/events/{id}/cancel` (`{comment?}`, `202`, organiser only)
 *   removes the organiser's copy and cancels the attendees'.
 * - Mail (`mail`, default on): requests, updates and cancellations are
 *   sent from the organiser's mailbox (Sent Items) to the attendees, and
 *   responses sent with `sendResponse` from the attendee's to the organiser,
 *   through the shared mailboxes, so they land in any fake account's Inbox.
 *   They are plain messages (no `eventMessage` type, no `.ics`).
 *
 * Every copy write goes through the Graph calendar store, so change
 * notifications reach the attendee's subscriptions too. Seed section
 * `graphAttendees`.
 */

import { assertKnownFields, FakeHttpError, FakeUnimplementedError } from "../../core/errors.ts";
import { defineModule, type FakeModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account } from "../../core/store.ts";
import { mailboxes } from "../../shared/mailbox.ts";
import { quirks } from "../../shared/quirks.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { authenticateGraphRequest, graphError, requireGraphScope, type GraphPrincipal } from "../entra/graph-auth.ts";
import { defineGraphThrottle } from "../entra/graph-throttle.ts";
import { identityOf } from "../entra/identity.ts";
import type { GraphAttendee, StoredEvent } from "../graph-calendar/event.ts";
import { graphCalendars, type GraphCalendars } from "../graph-calendar/store.ts";
import { formatEventDateTime, GRAPH_HOST, GraphInputError, isEventIdShape, NO_RESPONSE_TIME, parsePrefer } from "../graph-calendar/wire.ts";

/** Tags this module's own store writes, so its listener skips them. */
const ORIGIN = "graph-attendees";
const CANCELED_PREFIX = "Canceled: ";

const WRITE_OWN = ["Calendars.ReadWrite", "Calendars.ReadWrite.Shared"];
const WRITE_OTHER = ["Calendars.ReadWrite.Shared"];

const ROOTS = [
  { prefix: "/v1.0/me", tag: "me" },
  { prefix: "/v1.0/users/:user", tag: "users" },
] as const;

/** The RSVP actions, the response each records, and the response mail's subject prefix. */
export const RESPONSE_ACTIONS = {
  accept: { response: "accepted", prefix: "Accepted" },
  tentativelyAccept: { response: "tentativelyAccepted", prefix: "Tentative" },
  decline: { response: "declined", prefix: "Declined" },
} as const;
type Action = keyof typeof RESPONSE_ACTIONS;

export interface GraphAttendeesOptions {
  /** Send meeting mail through the shared mailboxes. Default true. */
  mail?: boolean;
  /** A time change resets every attendee's response. Default true. */
  resetResponsesOnMove?: boolean;
}

function isObj(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

const lower = (s: string) => s.toLowerCase();

/** The meeting's own content changed (what Exchange sends an update for). */
function meetingChanged(b: StoredEvent, a: StoredEvent): boolean {
  return (
    b.subject !== a.subject ||
    b.body.content !== a.body.content ||
    b.body.contentType !== a.body.contentType ||
    b.location !== a.location ||
    b.sensitivity !== a.sensitivity ||
    JSON.stringify(b.recurrence ?? null) !== JSON.stringify(a.recurrence ?? null) ||
    moved(b, a)
  );
}

function moved(b: StoredEvent, a: StoredEvent): boolean {
  return b.startMs !== a.startMs || b.endMs !== a.endMs || b.isAllDay !== a.isAllDay;
}

function attendeeSetChanged(b: StoredEvent, a: StoredEvent): boolean {
  const key = (e: StoredEvent) => e.attendees.map((x) => `${lower(x.emailAddress.address)}|${x.type}`).join(",");
  return key(b) !== key(a);
}

export function createGraphAttendeesModule(options: GraphAttendeesOptions = {}): FakeModule {
  const sendMail = options.mail !== false;
  const resetOnMove = options.resetResponsesOnMove !== false;

  return defineModule({
    name: "graph-attendees",
    setup(ctx) {
      const store = graphCalendars(ctx);
      const meetings = meetingService(ctx, store, { sendMail, resetOnMove });
      defineGraphThrottle(ctx, quirks(ctx), "accept, tentativelyAccept, decline and cancel requests");

      store.onWrite((w) => {
        if (w.origin === ORIGIN) return;
        if (w.kind === "create" && w.after?.isOrganizer) meetings.created(w.owner, w.after, {});
        else if (w.kind === "update" && w.before?.isOrganizer && w.after?.isOrganizer) meetings.updated(w.owner, w.before, w.after);
        else if (w.kind === "delete" && w.before?.isOrganizer) meetings.deleted(w.owner, w.before, null);
      });

      const fail = (rctx: RouteContext, status: number, code: string, message: string) => graphError(ctx, rctx.request, status, code, message);

      const handle =
        (fn: (rctx: RouteContext) => Response | Promise<Response>) =>
        async (rctx: RouteContext): Promise<Response> => {
          try {
            return await fn(rctx);
          } catch (err) {
            if (err instanceof GraphInputError) throw fail(rctx, err.status, err.code, err.message);
            throw err;
          }
        };

      /** As the calendar routes: the mailbox `/users/{user}` names, visible to the principal. */
      const resolveUser = (rctx: RouteContext, principal: GraphPrincipal, raw: string): Account => {
        const dir = ctx.directory;
        const key = raw.trim();
        const account =
          dir.findBySubject(MICROSOFT_PROVIDER, key) ??
          dir.findBySubject(MICROSOFT_PROVIDER, key.toLowerCase()) ??
          (key.includes("@") ? dir.findAccount(MICROSOFT_PROVIDER, key) : undefined);
        if (account === undefined || (accountRef(account) !== accountRef(principal.account) && identityOf(dir, account).tid !== principal.tenantId)) {
          throw fail(rctx, 404, "ErrorInvalidUser", `The requested user '${raw}' is invalid.`);
        }
        return account;
      };

      /** Authenticates and checks write access to the mailbox, then finds the event. */
      const target = (rctx: RouteContext): { owner: Account; event: StoredEvent } => {
        const principal = authenticateGraphRequest(ctx, rctx.request);
        const user = rctx.params.user;
        const owner = user === undefined ? principal.account : resolveUser(rctx, principal, user);
        const own = accountRef(owner) === accountRef(principal.account);
        requireGraphScope(ctx, rctx.request, principal, own ? WRITE_OWN : WRITE_OTHER);
        if (!store.canAccess(principal.account, owner, "write")) {
          throw fail(rctx, 403, "ErrorAccessDenied", "Access is denied. Check credentials and try again.");
        }
        parsePrefer(rctx.request.headers.get("prefer"));
        const id = rctx.params.id!;
        if (!isEventIdShape(id)) throw fail(rctx, 400, "ErrorInvalidIdMalformed", "Id is malformed.");
        const event = store.get(owner, id);
        if (!event) throw fail(rctx, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return { owner, event };
      };

      const readBody = async (rctx: RouteContext, known: readonly string[], where: string): Promise<{ comment: string; sendResponse: boolean }> => {
        const text = await rctx.request.text();
        let body: unknown;
        try {
          body = text.trim() === "" ? {} : (JSON.parse(text) as unknown);
        } catch {
          throw new GraphInputError("BadRequest", "Unable to read JSON request payload. Please ensure Content-Type header is set and payload is of valid JSON format.");
        }
        if (!isObj(body)) throw new GraphInputError("BadRequest", "Empty Payload. JSON content expected.");
        assertKnownFields(body, known, where);
        if (body.comment !== undefined && body.comment !== null && typeof body.comment !== "string") {
          throw new GraphInputError("ErrorInvalidRequest", "Property 'comment' must be a string.");
        }
        if (body.sendResponse !== undefined && typeof body.sendResponse !== "boolean") {
          throw new GraphInputError("ErrorInvalidRequest", "Property 'sendResponse' must be a boolean.");
        }
        return { comment: (body.comment as string | undefined | null) ?? "", sendResponse: body.sendResponse !== false };
      };

      const accepted202 = () => new Response(null, { status: 202 });

      for (const root of ROOTS) {
        for (const action of Object.keys(RESPONSE_ACTIONS) as Action[]) {
          ctx.route({
            name: `${root.tag}.events.${action}`,
            method: "POST",
            host: GRAPH_HOST,
            path: `${root.prefix}/events/:id/${action}`,
            headers: ["prefer"],
            handler: handle(async (rctx) => {
              const { owner, event } = target(rctx);
              const body = await readBody(rctx, ["comment", "sendResponse"], `POST /events/{id}/${action}`);
              if (event.isOrganizer) {
                throw new GraphInputError("ErrorInvalidRequest", "Your request can't be completed. You can't respond to a meeting you organized.");
              }
              if (event.isCancelled) throw new GraphInputError("ErrorInvalidRequest", "Your request can't be completed. The meeting has been canceled.");
              meetings.respond(owner, event, action, body);
              return accepted202();
            }),
          });
        }
        ctx.route({
          name: `${root.tag}.events.cancel`,
          method: "POST",
          host: GRAPH_HOST,
          path: `${root.prefix}/events/:id/cancel`,
          headers: ["prefer"],
          handler: handle(async (rctx) => {
            const { owner, event } = target(rctx);
            const { comment } = await readBody(rctx, ["comment"], "POST /events/{id}/cancel");
            if (!event.isOrganizer) throw new GraphInputError("ErrorInvalidRequest", "Your request can't be completed. Only the meeting organizer can cancel it.");
            // The delete is this module's own write: cancel the copies here, with the comment.
            store.remove(owner, event.immutableId, { origin: ORIGIN });
            meetings.deleted(owner, event, comment);
            return accepted202();
          }),
        });
      }

      ctx.seedSection("graphAttendees", (value) => seed(ctx, store, meetings, value));
    },
  });
}

interface MeetingService {
  created(owner: Account, organizerCopy: StoredEvent, opts: { silent?: boolean; noMail?: boolean }): void;
  updated(owner: Account, before: StoredEvent, after: StoredEvent): void;
  /** `comment` is the cancellation's text (null for a plain delete). */
  deleted(owner: Account, organizerCopy: StoredEvent, comment: string | null): void;
  respond(owner: Account, copy: StoredEvent, action: Action, body: { comment: string; sendResponse: boolean }, opts?: { silent?: boolean; noMail?: boolean }): void;
}

function meetingService(ctx: ModuleContext, store: GraphCalendars, config: { sendMail: boolean; resetOnMove: boolean }): MeetingService {
  const dir = ctx.directory;
  const write = (silent?: boolean) => ({ origin: ORIGIN, ...(silent ? { silent: true } : {}) });
  const nowStamp = () => new Date(ctx.clock.now()).toISOString().replace(/\.\d{3}Z$/, "Z");

  /** The Microsoft accounts an event's attendees name (one per account, never its organiser). */
  const targets = (organizer: Account, ev: StoredEvent): Account[] => {
    const out = new Map<string, Account>();
    for (const a of ev.attendees) {
      const acct = dir.findAccount(MICROSOFT_PROVIDER, a.emailAddress.address);
      if (!acct || accountRef(acct) === accountRef(organizer)) continue;
      out.set(accountRef(acct), acct);
    }
    return [...out.values()];
  };

  /** Attendee addresses mail goes to: every attendee but the organiser, once each. */
  const recipients = (organizer: Account, list: GraphAttendee[]): string[] => {
    const seen = new Set<string>();
    const out: string[] = [];
    for (const a of list) {
      const address = lower(a.emailAddress.address);
      const acct = dir.findAccount(MICROSOFT_PROVIDER, address);
      if ((acct && accountRef(acct) === accountRef(organizer)) || seen.has(address)) continue;
      seen.add(address);
      out.push(address);
    }
    return out;
  };

  const mail = (from: Account, to: string[], subject: string, text: string, kind: string, iCalUId: string) => {
    if (!config.sendMail || to.length === 0) return;
    mailboxes(ctx).send({ owner: from, to, subject, text, meta: { meetingMessageType: kind, iCalUId } });
  };

  const bodyText = (ev: StoredEvent) => ev.body.content;

  /** Copies the organiser's meeting content onto an attendee's copy. */
  const applyMeeting = (copy: StoredEvent, org: StoredEvent) => {
    copy.subject = org.subject;
    copy.body = { ...org.body };
    copy.startMs = org.startMs;
    copy.endMs = org.endMs;
    copy.isAllDay = org.isAllDay;
    copy.location = org.location;
    copy.sensitivity = org.sensitivity;
    copy.organizer = { ...org.organizer };
    copy.attendees = org.attendees.map((a) => ({ type: a.type, emailAddress: { ...a.emailAddress }, status: { response: "none", time: NO_RESPONSE_TIME } }));
    copy.isOnlineMeeting = org.isOnlineMeeting;
    copy.onlineMeetingProvider = org.onlineMeetingProvider;
    copy.joinUrl = org.joinUrl;
    if (org.timeZone === undefined) delete copy.timeZone;
    else copy.timeZone = org.timeZone;
    if (org.endTimeZone === undefined) delete copy.endTimeZone;
    else copy.endTimeZone = org.endTimeZone;
    // A series is copied whole (the attendee's mailbox expands it); its
    // occurrences' changes reach the copy's occurrences by iCalUId.
    if (org.type === "seriesMaster" && org.recurrence) {
      copy.type = "seriesMaster";
      copy.recurrence = JSON.parse(JSON.stringify(org.recurrence));
      copy.cancelledDates ??= [];
    }
  };

  const unanswered = (copy: StoredEvent) => {
    copy.responseStatus = { response: "notResponded", time: NO_RESPONSE_TIME };
    copy.showAs = "tentative";
    copy.isCancelled = false;
  };

  /** Creates the attendee's copy, or revives the one they still hold. */
  const invite = (acct: Account, org: StoredEvent, silent?: boolean) => {
    const existing = store.findByICalUId(acct, org.iCalUId).find((e) => !e.isOrganizer);
    if (existing) {
      store.mutate(acct, existing.immutableId, (c) => (applyMeeting(c, org), unanswered(c)), write(silent));
      return;
    }
    // One occurrence of a series the attendee holds no copy of (declined, deleted): not a meeting of its own.
    if (org.seriesMasterId !== undefined) return;
    const time = (ms: number) => ({ dateTime: formatEventDateTime(ms), timeZone: "UTC" });
    store.create(
      acct,
      { start: time(org.startMs), end: time(org.endMs) },
      {
        ...write(silent),
        iCalUId: org.iCalUId,
        organizer: { ...org.organizer },
        responseStatus: { response: "notResponded", time: NO_RESPONSE_TIME },
        init: (c) => (applyMeeting(c, org), unanswered(c)),
      },
    );
  };

  const cancelCopy = (acct: Account, org: StoredEvent) => {
    const cancel = (id: string, subject: string) =>
      store.mutate(
        acct,
        id,
        (e) => {
          e.isCancelled = true;
          e.subject = `${CANCELED_PREFIX}${subject}`;
        },
        write(),
      );
    for (const c of store.findByICalUId(acct, org.iCalUId)) {
      if (c.isOrganizer) continue;
      if (!c.isCancelled) cancel(c.immutableId, org.subject);
      // A cancelled series takes its stored occurrences (answered or changed ones) with it.
      if (c.type !== "seriesMaster") continue;
      for (const x of store.list(acct)) {
        if (x.seriesMasterId === c.immutableId && !x.isCancelled) cancel(x.immutableId, x.subject);
      }
    }
  };

  /** The organiser's copy of the meeting an attendee's copy belongs to. */
  const organizerCopyOf = (copy: StoredEvent): { acct: Account; event: StoredEvent } | undefined => {
    const acct = dir.findAccount(MICROSOFT_PROVIDER, copy.organizer.address);
    if (!acct) return undefined;
    const event = store.findByICalUId(acct, copy.iCalUId).find((e) => e.isOrganizer);
    return event ? { acct, event } : undefined;
  };

  /** Whether attendee entry `a` is the mailbox `who`. */
  const names = (a: GraphAttendee, who: Account) => {
    const acct = dir.findAccount(MICROSOFT_PROVIDER, a.emailAddress.address);
    return acct !== undefined && accountRef(acct) === accountRef(who);
  };

  return {
    created(owner, org, opts) {
      if (org.attendees.length === 0) return;
      for (const acct of targets(owner, org)) invite(acct, org, opts.silent);
      if (!opts.noMail) mail(owner, recipients(owner, org.attendees), org.subject, bodyText(org), "meetingRequest", org.iCalUId);
    },

    updated(owner, before, after) {
      const was = new Map(targets(owner, before).map((a) => [accountRef(a), a]));
      const now = new Map(targets(owner, after).map((a) => [accountRef(a), a]));
      for (const [ref, acct] of was) if (!now.has(ref)) cancelCopy(acct, after);
      const changed = meetingChanged(before, after);
      const reset = config.resetOnMove && moved(before, after);
      const listChanged = attendeeSetChanged(before, after);
      for (const [ref, acct] of now) {
        if (!was.has(ref)) {
          invite(acct, after);
          continue;
        }
        if (!changed && !listChanged) continue;
        const copyEv = store.findByICalUId(acct, after.iCalUId).find((e) => !e.isOrganizer);
        if (!copyEv) {
          // Declined or deleted: an update is delivered as a new request, which puts it back.
          if (changed) invite(acct, after);
          continue;
        }
        store.mutate(
          acct,
          copyEv.immutableId,
          (c) => {
            const keep = { response: c.responseStatus, showAs: c.showAs, cancelled: c.isCancelled };
            applyMeeting(c, after);
            c.isCancelled = keep.cancelled;
            if (reset) unanswered(c);
            else {
              c.responseStatus = keep.response;
              c.showAs = keep.showAs;
            }
          },
          write(),
        );
      }
      if (reset && after.attendees.some((a) => a.status.response !== "none")) {
        store.mutate(
          owner,
          after.immutableId,
          (e) => {
            for (const a of e.attendees) a.status = { response: "none", time: NO_RESPONSE_TIME };
          },
          write(),
        );
      }
      // Mail: cancellations to the removed, requests to the added, updates to the rest when the meeting changed.
      const beforeTo = recipients(owner, before.attendees);
      const afterTo = recipients(owner, after.attendees);
      const removed = beforeTo.filter((a) => !afterTo.includes(a));
      const added = afterTo.filter((a) => !beforeTo.includes(a));
      const stayed = afterTo.filter((a) => beforeTo.includes(a));
      mail(owner, removed, `${CANCELED_PREFIX}${after.subject}`, "", "meetingCancelled", after.iCalUId);
      mail(owner, added, after.subject, bodyText(after), "meetingRequest", after.iCalUId);
      if (changed) mail(owner, stayed, after.subject, bodyText(after), "meetingRequest", after.iCalUId);
    },

    deleted(owner, org, comment) {
      for (const acct of targets(owner, org)) cancelCopy(acct, org);
      mail(owner, recipients(owner, org.attendees), `${CANCELED_PREFIX}${org.subject}`, comment ?? "", "meetingCancelled", org.iCalUId);
    },

    respond(owner, copyEv, action, body, opts = {}) {
      const { response, prefix } = RESPONSE_ACTIONS[action];
      const time = nowStamp();
      const org = organizerCopyOf(copyEv);
      if (action === "decline") {
        // Exchange takes a declined meeting off the attendee's calendar.
        store.remove(owner, copyEv.immutableId, write(opts.silent));
      } else {
        store.mutate(
          owner,
          copyEv.immutableId,
          (c) => {
            c.responseStatus = { response, time };
            c.showAs = action === "accept" ? (org?.event.showAs ?? "busy") : "tentative";
          },
          write(opts.silent),
        );
      }
      if (!body.sendResponse) return;
      if (org) {
        store.mutate(
          org.acct,
          org.event.immutableId,
          (e) => {
            for (const a of e.attendees) if (names(a, owner)) a.status = { response, time };
          },
          write(opts.silent),
        );
      }
      if (!opts.noMail) mail(owner, [lower(copyEv.organizer.address)], `${prefix}: ${org?.event.subject ?? copyEv.subject}`, body.comment, `meeting${prefix}`, copyEv.iCalUId);
    },
  };
}

const SEED_RESPONSES: Record<string, Action> = { accepted: "accept", tentativelyAccepted: "tentativelyAccept", declined: "decline" };

/**
 * `{meetings: [{mailbox, iCalUId?, responses?: {address: accepted |
 * tentativelyAccepted | declined}, ...a POST /events body}]}`: the
 * organiser's event, its attendee copies, and the responses given (as with
 * `sendResponse`). Silent: no notifications, no mail.
 */
function seed(ctx: ModuleContext, store: GraphCalendars, meetings: MeetingService, value: unknown): unknown {
  if (!isObj(value)) throw new Error("graphAttendees must be an object");
  for (const key of Object.keys(value)) if (key !== "meetings") throw new Error(`graphAttendees: unknown field ${JSON.stringify(key)}`);
  const list = value.meetings ?? [];
  if (!Array.isArray(list)) throw new Error("graphAttendees.meetings must be an array");
  let created = 0;
  for (const [i, raw] of list.entries()) {
    const where = `graphAttendees.meetings[${i}]`;
    if (!isObj(raw)) throw new Error(`${where} must be an object`);
    const { mailbox, iCalUId, responses = {}, ...body } = raw;
    if (typeof mailbox !== "string") throw new Error(`${where}.mailbox must be an address`);
    if (iCalUId !== undefined && typeof iCalUId !== "string") throw new Error(`${where}.iCalUId must be a string`);
    if (!isObj(responses)) throw new Error(`${where}.responses must be an object`);
    const owner = ctx.directory.findAccount(MICROSOFT_PROVIDER, mailbox);
    if (!owner) throw new Error(`${where}: no Microsoft account ${mailbox}`);
    const answers: [Account, Action][] = [];
    for (const [address, response] of Object.entries(responses)) {
      const action = typeof response === "string" ? SEED_RESPONSES[response] : undefined;
      if (!action) throw new Error(`${where}.responses: ${JSON.stringify(response)} is not accepted, tentativelyAccepted or declined`);
      const acct = ctx.directory.findAccount(MICROSOFT_PROVIDER, address);
      if (!acct) throw new Error(`${where}.responses: no Microsoft account ${address}`);
      answers.push([acct, action]);
    }
    let org: StoredEvent;
    try {
      org = store.create(owner, body, { silent: true, ...(iCalUId !== undefined ? { iCalUId } : {}) });
    } catch (err) {
      if (err instanceof GraphInputError || err instanceof FakeUnimplementedError || err instanceof FakeHttpError) throw new Error(`${where}: ${err.message}`);
      throw err;
    }
    meetings.created(owner, org, { silent: true, noMail: true });
    for (const [acct, action] of answers) {
      const copyEv = store.findByICalUId(acct, org.iCalUId).find((e) => !e.isOrganizer);
      if (!copyEv) throw new Error(`${where}.responses: ${acct.address} is not an attendee`);
      meetings.respond(acct, copyEv, action, { comment: "", sendResponse: true }, { silent: true, noMail: true });
    }
    created++;
  }
  return { meetings: created };
}

export const graphAttendees: FakeModule = createGraphAttendeesModule();
