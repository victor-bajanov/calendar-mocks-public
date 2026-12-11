/**
 * Microsoft Graph mail on `graph.microsoft.com/v1.0`, for `/me` and
 * `/users/{id | userPrincipalName}`: `sendMail`, folder message lists
 * (`inbox`, `sentitems`), `messages`, one message, and its file
 * attachments. Mail lives in the shared mailbox store, so a message sent
 * here lands in any fake recipient's Inbox, whichever provider holds it.
 *
 * Delegation is a seeded grant per (mailbox, delegate): `sendAs`,
 * `sendOnBehalf`, `fullAccess` (Exchange's mailbox permissions).
 */

import { FakeUnimplementedError, json } from "../../core/errors.ts";
import { defineModule, type FakeModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account, type Json } from "../../core/store.ts";
import { INBOX, mailboxes, SENT, type MailMessage, type MessageInput } from "../../shared/mailbox.ts";
import { authenticateGraphRequest, graphError, requireGraphScope, type GraphPrincipal } from "../entra/graph-auth.ts";
import { MICROSOFT_PROVIDER } from "../entra/constants.ts";
import { mailOf } from "../entra/identity.ts";
import {
  applySelect,
  MailInputError,
  parseMessage,
  parseSelect,
  renderAttachment,
  renderMessage,
  requireRecipients,
  type ParsedMessage,
  type Recipient,
} from "./message.ts";
import { parseListQuery, sortMessages } from "./query.ts";

export const GRAPH_HOST = "graph.microsoft.com";
const MESSAGE_ID_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789";

/** Well-known folder names the fake models, to the store's folders. */
const FOLDERS: Record<string, string> = { inbox: INBOX, sentitems: SENT };
const GRAPH_FOLDER: Record<string, string> = { [INBOX]: "inbox", [SENT]: "sentitems" };

export interface MailboxGrant {
  /** The mailbox's and the delegate's `accountRef`. */
  mailbox: string;
  delegate: string;
  sendAs: boolean;
  sendOnBehalf: boolean;
  fullAccess: boolean;
}

interface GraphMailState {
  grants: MailboxGrant[];
}

const LIST_QUERY = ["$filter", "$orderby", "$select", "$top", "$skip", "$search"] as const;

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function setup(ctx: ModuleContext): void {
  const mail = mailboxes(ctx);
  mail.configureProvider(MICROSOFT_PROVIDER, {
    id: (ids, kind) => {
      if (kind === "messageId") {
        const t = () => ids.token("graph-mail.internet-id", { length: 20, alphabet: MESSAGE_ID_ALPHABET });
        return `<${t()}@${t()}.outlook.example.test>`;
      }
      const prefix = kind === "thread" ? "AAQk" : "AAMk";
      return ids.token(`graph-mail.${kind}`, { length: 96, prefix, alphabet: "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_" });
    },
    selfDelivery: "copy",
  });
  const state = ctx.state<GraphMailState>("state", { init: () => ({ grants: [] }) });

  const fail = (request: Request, status: number, code: string, message: string) => graphError(ctx, request, status, code, message);
  const translate = (request: Request, err: unknown): never => {
    if (err instanceof MailInputError) throw fail(request, err.status, err.code, err.message);
    throw err;
  };

  const msAccount = (address: string): Account | undefined => ctx.directory.findAccount(MICROSOFT_PROVIDER, address);
  const grantFor = (mailbox: Account, delegate: Account): MailboxGrant | undefined =>
    state.get().grants.find((g) => g.mailbox === accountRef(mailbox) && g.delegate === accountRef(delegate));

  /** The mailbox a path names: `/me`, or `/users/{oid | upn}`. */
  const mailboxOf = (rctx: RouteContext, principal: GraphPrincipal): Account => {
    const user = rctx.params.user;
    if (user === undefined) return principal.account;
    const found = ctx.directory.findBySubject(MICROSOFT_PROVIDER, user) ?? msAccount(user);
    if (!found) throw fail(rctx.request, 404, "ErrorInvalidUser", `The requested user '${user}' is invalid.`);
    return found;
  };
  const same = (a: Account, b: Account) => accountRef(a) === accountRef(b);

  /** Authenticates a read and resolves the mailbox it may read. */
  const readable = (rctx: RouteContext): { principal: GraphPrincipal; mailbox: Account } => {
    const principal = authenticateGraphRequest(ctx, rctx.request);
    const mailbox = mailboxOf(rctx, principal);
    if (same(mailbox, principal.account)) {
      requireGraphScope(ctx, rctx.request, principal, ["Mail.Read", "Mail.ReadWrite"]);
    } else {
      requireGraphScope(ctx, rctx.request, principal, ["Mail.Read.Shared", "Mail.ReadWrite.Shared"]);
      if (!grantFor(mailbox, principal.account)?.fullAccess) {
        throw fail(rctx.request, 403, "ErrorAccessDenied", "Access is denied. Check credentials and try again.");
      }
    }
    return { principal, mailbox };
  };

  /** Applies `Prefer`; answers the `Preference-Applied` value, if any. */
  const preferences = (request: Request): string | null => {
    const raw = request.headers.get("prefer");
    if (raw === null) return null;
    let applied: string | null = null;
    for (const part of raw.split(",").map((s) => s.trim()).filter(Boolean)) {
      const m = /^([\w.-]+)\s*=\s*"?([^"]*)"?$/.exec(part);
      const key = m?.[1]?.toLowerCase();
      if (key === "idtype" && m![2] === "ImmutableId") applied = 'IdType="ImmutableId"';
      else if (key === "outlook.timezone") continue; // message datetimes are always UTC
      else throw new FakeUnimplementedError({ kind: "header", header: "prefer", what: `Prefer ${JSON.stringify(part)} on a Graph mail route` });
    }
    return applied;
  };
  const withPreference = (body: unknown, applied: string | null) => json(body, applied === null ? {} : { headers: { "preference-applied": applied } });

  const contextUrl = (mailbox: Account, path: string, select: string[] | null) =>
    `https://${GRAPH_HOST}/v1.0/$metadata#users('${mailbox.subject}')/${path}${select === null ? "" : `(${select.join(",")})`}`;

  // ---- sendMail ----

  const toInput = (owner: Account, m: ParsedMessage, from: Recipient | null, sender: Account | null): MessageInput => {
    const addr = (r: Recipient) => ({ name: r.name, address: r.address });
    return {
      owner,
      ...(from === null ? {} : { from: addr(from) }),
      to: m.to.map(addr),
      cc: m.cc.map(addr),
      bcc: m.bcc.map(addr),
      replyTo: m.replyTo.map(addr),
      subject: m.subject,
      html: m.html,
      text: m.text,
      attachments: m.attachments,
      ...(sender === null ? {} : { meta: { sender: { name: sender.displayName, address: mailOf(sender) } } }),
    };
  };
  /** An account as Exchange stamps it on mail: its primary SMTP address, not its UPN. */
  const asRecipient = (a: Account): Recipient => ({ name: a.displayName, address: mailOf(a) });

  const sendMail = async (rctx: RouteContext): Promise<Response> => {
    const { request } = rctx;
    const principal = authenticateGraphRequest(ctx, request);
    const mailbox = mailboxOf(rctx, principal);
    const contentType = (request.headers.get("content-type") ?? "").split(";")[0]!.trim().toLowerCase();
    if (contentType !== "application/json") {
      throw new FakeUnimplementedError({ kind: "behaviour", what: `sendMail with a ${JSON.stringify(contentType || "missing")} body (only the JSON message format is modelled)` });
    }
    let body: unknown;
    try {
      body = JSON.parse(await request.text());
    } catch {
      throw fail(request, 400, "BadRequest", "Unable to read JSON request payload. Please ensure Content-Type header is set and payload is of valid JSON format.");
    }
    if (!isObject(body) || body.message === undefined) throw fail(request, 400, "ErrorInvalidRequest", "The message is required.");
    const known = ["message", "saveToSentItems"];
    for (const field of Object.keys(body)) {
      if (!known.includes(field)) throw new FakeUnimplementedError({ kind: "body_field", field, what: `body field ${JSON.stringify(field)} on sendMail` });
    }
    const save = body.saveToSentItems ?? true;
    if (typeof save !== "boolean") throw fail(request, 400, "ErrorInvalidRequest", "saveToSentItems must be a boolean.");
    let parsed: ParsedMessage;
    try {
      parsed = parseMessage(body.message);
      requireRecipients(parsed);
    } catch (err) {
      return translate(request, err);
    }

    let input: MessageInput;
    if (!same(mailbox, principal.account)) {
      // Another user's sendMail: needs Send As (else not found, as live) and .Shared.
      const grant = grantFor(mailbox, principal.account);
      if (!grant?.sendAs) throw fail(request, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
      requireGraphScope(ctx, request, principal, ["Mail.Send.Shared"]);
      input = toInput(mailbox, parsed, asRecipient(mailbox), null);
    } else {
      requireGraphScope(ctx, request, principal, ["Mail.Send"]);
      const fromAccount = parsed.from === null ? principal.account : msAccount(parsed.from.address);
      if (fromAccount !== undefined && same(fromAccount, principal.account)) {
        input = toInput(principal.account, parsed, asRecipient(principal.account), null);
      } else {
        const grant = fromAccount && grantFor(fromAccount, principal.account);
        if (!fromAccount || !grant || !(grant.sendAs || grant.sendOnBehalf)) {
          throw fail(request, 403, "ErrorSendAsDenied", "The user account which was used to submit this request does not have the right to send mail on behalf of the specified sending account., Cannot submit message.");
        }
        input = toInput(principal.account, parsed, asRecipient(fromAccount), grant.sendAs ? fromAccount : principal.account);
      }
    }
    const { sent } = mail.send(input);
    if (!save) mail.remove(sent.owner, sent.id);
    return new Response(null, { status: 202 });
  };

  // ---- reads ----

  const page = (rctx: RouteContext, mailbox: Account, folder: string | null, path: string): Response => {
    const { request, url } = rctx;
    const applied = preferences(request);
    let q;
    let select;
    try {
      q = parseListQuery(url.searchParams);
      select = parseSelect(url.searchParams.get("$select"));
    } catch (err) {
      return translate(request, err);
    }
    const hits = mail.search(mailbox, {
      ...(folder === null ? {} : { folder }),
      ...(q.search === null ? {} : { text: q.search }),
      where: (m) => q.filter.every((c) => c.test(m)),
    });
    const ordered = q.search === null ? sortMessages(hits, q.orderBy) : sortMessages(hits, [{ property: "sentDateTime", descending: true }]);
    const slice = ordered.slice(q.skip, q.skip + q.top);
    const out: Record<string, Json> = {
      "@odata.context": contextUrl(mailbox, path, select),
      value: slice.map((m) => applySelect(renderMessage(m), select)),
    };
    if (q.skip + q.top < ordered.length) {
      const params = new URLSearchParams(url.searchParams);
      params.set("$skip", String(q.skip + q.top));
      out["@odata.nextLink"] = rctx.link(`https://${GRAPH_HOST}${url.pathname}?${params.toString()}`);
    }
    return withPreference(out, applied);
  };

  const folderOf = (rctx: RouteContext): string => {
    const name = rctx.params.folder!.toLowerCase();
    const folder = FOLDERS[name];
    if (folder === undefined) throw new FakeUnimplementedError({ kind: "behaviour", what: `mail folder ${JSON.stringify(rctx.params.folder)} (only inbox and sentitems are modelled)` });
    return folder;
  };

  const messageOf = (rctx: RouteContext, mailbox: Account): MailMessage => {
    const m = mail.get(mailbox, rctx.params.id!);
    if (!m) throw fail(rctx.request, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
    return m;
  };

  const prefixes = [
    { prefix: "/v1.0/me", tag: "me" },
    { prefix: "/v1.0/users/:user", tag: "user" },
  ];
  for (const { prefix, tag } of prefixes) {
    ctx.route({ name: `${tag}.sendMail`, method: "POST", host: GRAPH_HOST, path: `${prefix}/sendMail`, handler: sendMail });
    ctx.route({
      name: `${tag}.folder.messages`,
      method: "GET",
      host: GRAPH_HOST,
      path: `${prefix}/mailFolders/:folder/messages`,
      query: LIST_QUERY,
      headers: ["prefer"],
      handler: (rctx) => {
        const { mailbox } = readable(rctx);
        const folder = folderOf(rctx);
        return page(rctx, mailbox, folder, `mailFolders('${GRAPH_FOLDER[folder]}')/messages`);
      },
    });
    ctx.route({
      name: `${tag}.messages`,
      method: "GET",
      host: GRAPH_HOST,
      path: `${prefix}/messages`,
      query: LIST_QUERY,
      headers: ["prefer"],
      handler: (rctx) => page(rctx, readable(rctx).mailbox, null, "messages"),
    });
    ctx.route({
      name: `${tag}.message`,
      method: "GET",
      host: GRAPH_HOST,
      path: `${prefix}/messages/:id`,
      query: ["$select"],
      headers: ["prefer"],
      handler: (rctx) => {
        const { mailbox } = readable(rctx);
        const applied = preferences(rctx.request);
        let select;
        try {
          select = parseSelect(rctx.url.searchParams.get("$select"));
        } catch (err) {
          return translate(rctx.request, err);
        }
        const m = messageOf(rctx, mailbox);
        return withPreference({ "@odata.context": `${contextUrl(mailbox, "messages", select)}/$entity`, ...applySelect(renderMessage(m), select) }, applied);
      },
    });
    ctx.route({
      name: `${tag}.attachments`,
      method: "GET",
      host: GRAPH_HOST,
      path: `${prefix}/messages/:id/attachments`,
      headers: ["prefer"],
      handler: (rctx) => {
        const { mailbox } = readable(rctx);
        const applied = preferences(rctx.request);
        const m = messageOf(rctx, mailbox);
        return withPreference(
          { "@odata.context": contextUrl(mailbox, `messages('${m.id}')/attachments`, null), value: m.attachments.map((a) => renderAttachment(a, m)) },
          applied,
        );
      },
    });
    ctx.route({
      name: `${tag}.attachment`,
      method: "GET",
      host: GRAPH_HOST,
      path: `${prefix}/messages/:id/attachments/:attachmentId`,
      headers: ["prefer"],
      handler: (rctx) => {
        const { mailbox } = readable(rctx);
        const applied = preferences(rctx.request);
        const m = messageOf(rctx, mailbox);
        const a = m.attachments.find((x) => x.id === rctx.params.attachmentId);
        if (!a) throw fail(rctx.request, 404, "ErrorItemNotFound", "The specified object was not found in the store.");
        return withPreference({ "@odata.context": `${contextUrl(mailbox, `messages('${m.id}')/attachments`, null)}/$entity`, ...renderAttachment(a, m) }, applied);
      },
    });
  }

  // ---- seed ----

  ctx.seedSection("graphMail", (value) => {
    if (!isObject(value)) throw new Error("graphMail must be an object");
    for (const key of Object.keys(value)) {
      if (key !== "permissions" && key !== "messages") throw new Error(`graphMail: unknown field ${JSON.stringify(key)}`);
    }
    const account = (address: unknown, where: string): Account => {
      const a = typeof address === "string" ? msAccount(address) : undefined;
      if (!a) throw new Error(`graphMail ${where}: no Microsoft account ${JSON.stringify(address)}`);
      return a;
    };
    const grants: MailboxGrant[] = [];
    for (const [i, p] of ((value.permissions as unknown[] | undefined) ?? []).entries()) {
      const where = `permissions[${i}]`;
      if (!isObject(p)) throw new Error(`graphMail ${where} must be an object`);
      for (const key of Object.keys(p)) {
        if (!["mailbox", "delegate", "sendAs", "sendOnBehalf", "fullAccess"].includes(key)) throw new Error(`graphMail ${where}: unknown field ${JSON.stringify(key)}`);
      }
      for (const flag of ["sendAs", "sendOnBehalf", "fullAccess"]) {
        if (p[flag] !== undefined && typeof p[flag] !== "boolean") throw new Error(`graphMail ${where}.${flag} must be a boolean`);
      }
      grants.push({
        mailbox: accountRef(account(p.mailbox, `${where}.mailbox`)),
        delegate: accountRef(account(p.delegate, `${where}.delegate`)),
        sendAs: p.sendAs === true,
        sendOnBehalf: p.sendOnBehalf === true,
        fullAccess: p.fullAccess === true,
      });
    }
    const seeded: { owner: Account; folder: string; read: boolean; parsed: ParsedMessage }[] = [];
    for (const [i, e] of ((value.messages as unknown[] | undefined) ?? []).entries()) {
      const where = `messages[${i}]`;
      if (!isObject(e)) throw new Error(`graphMail ${where} must be an object`);
      for (const key of Object.keys(e)) {
        if (!["mailbox", "folder", "isRead", "message"].includes(key)) throw new Error(`graphMail ${where}: unknown field ${JSON.stringify(key)}`);
      }
      const owner = account(e.mailbox, `${where}.mailbox`);
      const folder = typeof e.folder === "string" ? FOLDERS[e.folder.toLowerCase()] : undefined;
      if (folder === undefined) throw new Error(`graphMail ${where}.folder must be "inbox" or "sentitems"`);
      if (e.isRead !== undefined && typeof e.isRead !== "boolean") throw new Error(`graphMail ${where}.isRead must be a boolean`);
      let parsed: ParsedMessage;
      try {
        parsed = parseMessage(e.message, `graphMail ${where}.message`);
      } catch (err) {
        if (err instanceof MailInputError || err instanceof FakeUnimplementedError) throw new Error(`graphMail ${where}: ${err.message}`);
        throw err;
      }
      seeded.push({ owner, folder, read: (e.isRead as boolean | undefined) ?? folder === SENT, parsed });
    }
    // Validated: now mutate.
    const s = state.get();
    for (const g of grants) {
      s.grants = s.grants.filter((x) => !(x.mailbox === g.mailbox && x.delegate === g.delegate));
      s.grants.push(g);
    }
    for (const { owner, folder, read, parsed } of seeded) {
      mail.put({ ...toInput(owner, parsed, parsed.from, null), folders: [folder], read });
    }
    return { permissions: grants.length, messages: seeded.length };
  });

}

/** The Graph mail module. */
export const graphMail: FakeModule = defineModule({ name: "graph-mail", setup });
