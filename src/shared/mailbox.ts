/**
 * Mailboxes: per-account messages in folders, shared by every mail module
 * (Gmail, Graph mail, a transactional sender), so mail sent through one
 * provider lands in the Inbox of a recipient on another.
 *
 * Neutral model: a message is a copy owned by one mailbox (keyed by
 * `accountRef`, so it survives a rename), in one or more folders (`sent`,
 * `inbox`, or anything a module files it under; a Gmail message can carry
 * several, a Graph one has one), with parsed addresses, a header list,
 * text and HTML bodies and attachments (base64). Copies of one sent message
 * share its `messageId` (RFC 822 Message-ID) and get their own ids, minted
 * in their provider's format (`configureProvider`).
 *
 * The store keeps the mail and answers neutral queries (`search`); the
 * provider modules parse their request formats (raw RFC 822, Graph JSON,
 * Gmail `q=`, Graph `$filter`) into calls here and format the results.
 * Shared per fake (`ctx.shared("mail")`), stored in the `mail.messages`
 * slot, so snapshots carry it.
 */

import type { ModuleContext } from "../core/module.ts";
import type { IdGenerator } from "../core/ids.ts";
import { accountRef, type Account, type Json } from "../core/store.ts";

export const SENT = "sent";
export const INBOX = "inbox";

export interface MailAddress {
  name: string | null;
  /** Lowercased. */
  address: string;
}

export interface MailHeader {
  name: string;
  value: string;
}

export interface MailAttachment {
  id: string;
  filename: string;
  contentType: string;
  /** Decoded size in bytes. */
  size: number;
  contentBase64: string;
  contentId: string | null;
  inline: boolean;
}

export interface MailMessage {
  id: string;
  /** The owning mailbox's `accountRef`. */
  owner: string;
  folders: string[];
  /** RFC 822 Message-ID, shared by every copy of one message. */
  messageId: string;
  threadId: string;
  from: MailAddress;
  to: MailAddress[];
  cc: MailAddress[];
  /** On the sender's copy only. */
  bcc: MailAddress[];
  replyTo: MailAddress[];
  subject: string;
  /** Virtual time, epoch ms. */
  sentAtMs: number;
  receivedAtMs: number;
  /** As given by the sending module, in order; the module renders the rest. */
  headers: MailHeader[];
  text: string | null;
  html: string | null;
  attachments: MailAttachment[];
  /** The original RFC 822 source, when the module had one. */
  raw: string | null;
  /** Free-form flags a module keeps (Gmail labels, Graph categories). */
  labels: string[];
  read: boolean;
  meta: Record<string, Json>;
}

export type AddressInput = string | { name?: string | null; address: string };

export interface AttachmentInput {
  filename: string;
  contentType: string;
  contentBase64: string;
  contentId?: string | null;
  inline?: boolean;
}

export interface MessageInput {
  /** The mailbox: an account or its `accountRef`. */
  owner: Account | string;
  /** Default: the owner's address and display name. */
  from?: AddressInput;
  to?: AddressInput[];
  cc?: AddressInput[];
  bcc?: AddressInput[];
  replyTo?: AddressInput[];
  subject?: string;
  headers?: MailHeader[];
  text?: string | null;
  html?: string | null;
  attachments?: AttachmentInput[];
  raw?: string | null;
  messageId?: string;
  /** Explicit thread (Gmail `threadId` on send); else threaded by `inReplyTo`. */
  threadId?: string;
  /** Message-ID this one replies to; threads it in every mailbox holding that one. */
  inReplyTo?: string;
  labels?: string[];
  meta?: Record<string, Json>;
}

export type IdKind = "message" | "thread" | "attachment" | "messageId";

export interface ProviderMailConfig {
  /** Mints ids for this provider's copies. Default: neutral tokens. */
  id?: (ids: IdGenerator, kind: IdKind) => string;
  /**
   * Mail a mailbox sends itself: one message in Sent and Inbox (`label`,
   * Gmail) or a separate Inbox copy (`copy`, the default; Graph).
   */
  selfDelivery?: "label" | "copy";
}

/** `string`: case-insensitive substring of the address or name. `{address}`: exact address. */
export type AddressMatch = string | { address: string };
/** `string`: case-insensitive substring. `{equals}`: exact. */
export type TextMatch = string | { equals: string };

export interface MailQuery {
  /** Membership of one folder. */
  folder?: string;
  from?: AddressMatch;
  /** Any recipient in `recipientFields` (default to, cc and bcc). */
  to?: AddressMatch;
  recipientFields?: ("to" | "cc" | "bcc")[];
  subject?: TextMatch;
  /** Subject, text or HTML contains it, case-insensitive. */
  text?: string;
  /** Inclusive lower bound on `dateField`, epoch ms. */
  after?: number;
  /** Exclusive upper bound on `dateField`, epoch ms. */
  before?: number;
  /** Default "sent". */
  dateField?: "sent" | "received";
  hasAttachment?: boolean;
  label?: string;
  unread?: boolean;
  messageId?: string;
  threadId?: string;
  /** Anything else a provider's query language needs. */
  where?: (message: MailMessage) => boolean;
}

export interface MessagePatch {
  folders?: string[];
  labels?: string[];
  read?: boolean;
  meta?: Record<string, Json>;
}

export interface Mailboxes {
  configureProvider(provider: string, config: ProviderMailConfig): void;
  /** Files the sender's copy in Sent and delivers a copy to each recipient that is a fake account. */
  send(input: MessageInput): { sent: MailMessage; delivered: MailMessage[] };
  /** Stores one message in the given folders, delivering nothing. */
  put(input: MessageInput & { folders: string[]; read?: boolean }): MailMessage;
  get(owner: Account | string, id: string): MailMessage | undefined;
  /** Matching messages in one mailbox, newest first. */
  search(owner: Account | string, query?: MailQuery): MailMessage[];
  update(owner: Account | string, id: string, patch: MessagePatch): MailMessage;
  remove(owner: Account | string, id: string): boolean;
  attachment(owner: Account | string, messageId: string, attachmentId: string): MailAttachment | undefined;
  /** Every message in every mailbox, oldest first. */
  all(): MailMessage[];
}

const B64 = /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/;

function decodedSize(b64: string): number {
  if (!B64.test(b64)) throw new Error("attachment content must be base64");
  return (b64.length / 4) * 3 - (b64.endsWith("==") ? 2 : b64.endsWith("=") ? 1 : 0);
}

function parseAddress(a: AddressInput): MailAddress {
  if (typeof a === "string") return { name: null, address: a.trim().toLowerCase() };
  return { name: a.name ?? null, address: a.address.trim().toLowerCase() };
}

function addressMatches(m: AddressMatch, a: MailAddress): boolean {
  if (typeof m !== "string") return a.address === m.address.trim().toLowerCase();
  const needle = m.toLowerCase();
  return a.address.includes(needle) || (a.name !== null && a.name.toLowerCase().includes(needle));
}

function textMatches(m: TextMatch, value: string): boolean {
  return typeof m === "string" ? value.toLowerCase().includes(m.toLowerCase()) : value === m.equals;
}

function createMailboxes(ctx: ModuleContext): Mailboxes {
  const slot = ctx.state<{ messages: MailMessage[] }>("messages", { init: () => ({ messages: [] }) });
  const providers = new Map<string, ProviderMailConfig>();

  const ownerAccount = (owner: Account | string): Account => {
    const ref = typeof owner === "string" ? owner : accountRef(owner);
    const account = ctx.directory.findByRef(ref);
    if (!account) throw new Error(`unknown account ${ref}`);
    return account;
  };
  const mint = (account: Account, kind: IdKind): string => {
    const gen = providers.get(account.provider)?.id;
    if (gen) return gen(ctx.ids, kind);
    return kind === "messageId" ? `<${ctx.ids.token("mail.messageId")}@mail.example.test>` : ctx.ids.token(`mail.${kind}`);
  };
  const threadFor = (account: Account, inReplyTo: string | undefined): string => {
    if (inReplyTo !== undefined) {
      const ref = accountRef(account);
      const parent = slot.get().messages.find((m) => m.owner === ref && m.messageId === inReplyTo);
      if (parent) return parent.threadId;
    }
    return mint(account, "thread");
  };

  const build = (
    account: Account,
    input: MessageInput,
    shared: { messageId: string; sentAtMs: number },
    folders: string[],
    read: boolean,
    senderCopy: boolean,
  ): MailMessage => ({
    id: mint(account, "message"),
    owner: accountRef(account),
    folders: [...folders],
    messageId: shared.messageId,
    threadId: senderCopy && input.threadId !== undefined ? input.threadId : threadFor(account, input.inReplyTo),
    from: input.from === undefined ? { name: ownerAccount(input.owner).displayName, address: ownerAccount(input.owner).address } : parseAddress(input.from),
    to: (input.to ?? []).map(parseAddress),
    cc: (input.cc ?? []).map(parseAddress),
    bcc: senderCopy ? (input.bcc ?? []).map(parseAddress) : [],
    replyTo: (input.replyTo ?? []).map(parseAddress),
    subject: input.subject ?? "",
    sentAtMs: shared.sentAtMs,
    receivedAtMs: ctx.clock.now(),
    headers: structuredClone(input.headers ?? []),
    text: input.text ?? null,
    html: input.html ?? null,
    attachments: (input.attachments ?? []).map((a) => ({
      id: mint(account, "attachment"),
      filename: a.filename,
      contentType: a.contentType,
      size: decodedSize(a.contentBase64),
      contentBase64: a.contentBase64,
      contentId: a.contentId ?? null,
      inline: a.inline ?? false,
    })),
    raw: input.raw ?? null,
    labels: [...(input.labels ?? [])],
    read,
    meta: structuredClone(input.meta ?? {}),
  });

  const find = (owner: Account | string, id: string): MailMessage | undefined => {
    const ref = accountRef(ownerAccount(owner));
    return slot.get().messages.find((m) => m.owner === ref && m.id === id);
  };

  const mail: Mailboxes = {
    configureProvider(provider, config) {
      if (providers.has(provider)) throw new Error(`mail for provider ${provider} is already configured`);
      providers.set(provider, { ...config });
    },

    send(input) {
      const sender = ownerAccount(input.owner);
      const messageId = input.messageId ?? mint(sender, "messageId");
      const shared = { messageId, sentAtMs: ctx.clock.now() };
      const recipients: Account[] = [];
      for (const a of [...(input.to ?? []), ...(input.cc ?? []), ...(input.bcc ?? [])].map(parseAddress)) {
        for (const acct of ctx.directory.findAccounts(a.address)) {
          if (!recipients.includes(acct)) recipients.push(acct);
        }
      }
      const toSelf = recipients.includes(sender);
      const merge = toSelf && providers.get(sender.provider)?.selfDelivery === "label";
      const sent = build(sender, input, shared, merge ? [SENT, INBOX] : [SENT], true, true);
      const copies = recipients
        .filter((r) => !(merge && r === sender))
        .map((r) => build(r, input, shared, [INBOX], false, false));
      slot.get().messages.push(sent, ...copies);
      return { sent: structuredClone(sent), delivered: structuredClone(copies) };
    },

    put(input) {
      const account = ownerAccount(input.owner);
      const m = build(account, input, { messageId: input.messageId ?? mint(account, "messageId"), sentAtMs: ctx.clock.now() }, input.folders, input.read ?? false, true);
      slot.get().messages.push(m);
      return structuredClone(m);
    },

    get(owner, id) {
      const m = find(owner, id);
      return m && structuredClone(m);
    },

    search(owner, query = {}) {
      const ref = accountRef(ownerAccount(owner));
      const fields = query.recipientFields ?? ["to", "cc", "bcc"];
      const date = (m: MailMessage) => (query.dateField === "received" ? m.receivedAtMs : m.sentAtMs);
      const hits = slot
        .get()
        .messages.map((m, i) => ({ m, i }))
        .filter(({ m }) => {
          if (m.owner !== ref) return false;
          if (query.folder !== undefined && !m.folders.includes(query.folder)) return false;
          if (query.from !== undefined && !addressMatches(query.from, m.from)) return false;
          if (query.to !== undefined && !fields.some((f) => m[f].some((a) => addressMatches(query.to!, a)))) return false;
          if (query.subject !== undefined && !textMatches(query.subject, m.subject)) return false;
          if (query.text !== undefined && ![m.subject, m.text ?? "", m.html ?? ""].some((v) => textMatches(query.text!, v))) return false;
          if (query.after !== undefined && date(m) < query.after) return false;
          if (query.before !== undefined && date(m) >= query.before) return false;
          if (query.hasAttachment !== undefined && m.attachments.length > 0 !== query.hasAttachment) return false;
          if (query.label !== undefined && !m.labels.includes(query.label)) return false;
          if (query.unread !== undefined && m.read === query.unread) return false;
          if (query.messageId !== undefined && m.messageId !== query.messageId) return false;
          if (query.threadId !== undefined && m.threadId !== query.threadId) return false;
          if (query.where !== undefined && !query.where(structuredClone(m))) return false;
          return true;
        });
      hits.sort((x, y) => date(y.m) - date(x.m) || y.i - x.i);
      return hits.map(({ m }) => structuredClone(m));
    },

    update(owner, id, patch) {
      const m = find(owner, id);
      if (!m) throw new Error(`unknown message ${id} in that mailbox`);
      if (patch.folders !== undefined) m.folders = [...patch.folders];
      if (patch.labels !== undefined) m.labels = [...patch.labels];
      if (patch.read !== undefined) m.read = patch.read;
      if (patch.meta !== undefined) m.meta = structuredClone(patch.meta);
      return structuredClone(m);
    },

    remove(owner, id) {
      const m = find(owner, id);
      if (!m) return false;
      const all = slot.get().messages;
      all.splice(all.indexOf(m), 1);
      return true;
    },

    attachment(owner, messageId, attachmentId) {
      const a = find(owner, messageId)?.attachments.find((x) => x.id === attachmentId);
      return a && structuredClone(a);
    },

    all() {
      return structuredClone(slot.get().messages);
    },
  };

  ctx.outbox("mail", () => mail.all().filter((m) => m.folders.includes(SENT)));
  return mail;
}

/** The fake's mailboxes (one store per fake). */
export function mailboxes(ctx: ModuleContext): Mailboxes {
  return ctx.shared("mail", createMailboxes);
}
