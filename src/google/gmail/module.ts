/**
 * Gmail API v1 (`users/{userId}/...`) on `gmail.googleapis.com` and
 * `www.googleapis.com`: messages.send (raw RFC 822), messages.list with
 * `q=`, messages.get (`full`, `metadata`, `minimal`, `raw`),
 * messages.attachments.get, settings.sendAs list and get. Mail lives in the
 * shared mailboxes (`src/shared/mailbox.ts`), so a send delivers to any fake
 * account on any provider and mail from other modules shows up here.
 * Authenticates with `googleBearer`, so mount it with `googleOAuth` (before
 * this module, so its seed accounts exist when this module's seed runs).
 */

import { assertKnownFields, json } from "../../core/errors.ts";
import { ALPHABETS, type IdGenerator } from "../../core/ids.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import type { RouteContext } from "../../core/router.ts";
import { accountRef, type Account, type StateHandle } from "../../core/store.ts";
import { quirks, type Quirks } from "../../shared/quirks.ts";
import { INBOX, mailboxes, SENT, type MailAddress, type MailHeader, type MailMessage, type Mailboxes } from "../../shared/mailbox.ts";
import { decodeToken, encodeToken } from "../../shared/tokens.ts";
import { googleBearer, type GoogleBearerAuth, type GoogleBearerIdentity } from "../oauth/bearer.ts";
import { base64ToBytes, decodeWords, formatAddress, header, isAttachment, parseAddressList, parseMime, renderRaw, summarise, type MimePart } from "./mime.ts";
import { compileQuery } from "./query.ts";
import { forbidden, fromBase64url, invalidArgument, notFound, toBase64url } from "./wire.ts";

export const GMAIL_HOSTS = ["gmail.googleapis.com", "www.googleapis.com"] as const;
const PROVIDER = "google";
const PREFIX = "/gmail/v1/users/:userId";
const SCOPE = (s: string) => `https://www.googleapis.com/auth/${s}`;
const FULL_ACCESS = "https://mail.google.com/";
const SEND_SCOPES = [FULL_ACCESS, SCOPE("gmail.send"), SCOPE("gmail.compose"), SCOPE("gmail.modify")];
const READ_SCOPES = [FULL_ACCESS, SCOPE("gmail.readonly"), SCOPE("gmail.modify")];
const METADATA = SCOPE("gmail.metadata");
const SETTINGS_READ_SCOPES = [...READ_SCOPES, SCOPE("gmail.settings.basic"), METADATA];
const MESSAGE_ID = /^[0-9a-f]{16}$/;
/** Labels a seeded message may carry. */
const SEED_LABELS = ["INBOX", "SENT", "UNREAD", "STARRED", "IMPORTANT"];
const SEND_AS_UNVERIFIED = "send_as_unverified";
const RAW_REQUIRED = "'raw' RFC822 payload message string or uploading message via /upload/* URL required";

export interface SendAsAlias {
  sendAsEmail: string;
  displayName: string;
  replyToAddress: string;
  signature: string;
  isDefault: boolean;
  treatAsAlias: boolean;
  verificationStatus: "accepted" | "pending";
}

interface GmailState {
  /** Send-as aliases (beyond the primary address) by `accountRef`. */
  sendAs: Record<string, SendAsAlias[]>;
  /** Last historyId handed out. */
  history: number;
}

type Slot = StateHandle<GmailState>;

interface Deps {
  ctx: ModuleContext;
  slot: Slot;
  mail: Mailboxes;
  auth: GoogleBearerAuth;
  quirks: Quirks;
}

const rfc822Id = (ids: IdGenerator) => `<CA${ids.token("gmail.rfc822", { length: 40, alphabet: ALPHABETS.alphanumeric })}@mail.gmail.com>`;

export const gmail = defineModule({
  name: "google.gmail",
  setup(ctx) {
    const slot = ctx.state<GmailState>("state", { init: () => ({ sendAs: {}, history: 1000 }) });
    const mail = mailboxes(ctx);
    mail.configureProvider(PROVIDER, {
      id: (ids, kind) => {
        if (kind === "messageId") return rfc822Id(ids);
        if (kind === "attachment") return ids.token("gmail.attachment", { length: 64, alphabet: ALPHABETS.base64url, prefix: "ANGjdJ" });
        return ids.token(`gmail.${kind}`, { length: 16, alphabet: ALPHABETS.hex });
      },
      selfDelivery: "label",
    });
    const q = quirks(ctx);
    q.define({
      name: SEND_AS_UNVERIFIED,
      description:
        "the account's accepted send-as aliases read as verificationStatus pending (settings.sendAs list and get), and a send from one " +
        "has its From rewritten to the account's address; the stored aliases are unchanged. Scoped by the account",
      cites:
        "Gmail API users.settings.sendAs: an alias can be used as From only once verificationStatus is accepted; a send with any other " +
        "From goes out from the account's own address (a live probe found Gmail rewrites, rather than refuses, such a From)",
    });
    const deps: Deps = { ctx, slot, mail, auth: googleBearer(ctx), quirks: q };
    registerSend(deps);
    registerRead(deps);
    registerSendAs(deps);
    registerSeed(deps);
  },
});

/** Authenticates, then checks `userId` is `me` or the caller's own address. */
function caller(deps: Deps, rc: RouteContext, anyOf: readonly string[]): GoogleBearerIdentity {
  const who = deps.auth(rc.request, { anyOf });
  const userId = rc.params.userId!;
  if (userId !== "me" && userId.toLowerCase() !== who.account.address) throw forbidden(`Delegation denied for ${who.account.address}`);
  return who;
}

function route(deps: Deps, name: string, method: string, path: string, query: string[], handler: (rc: RouteContext) => Response | Promise<Response>): void {
  deps.ctx.route({ name, method, host: GMAIL_HOSTS, path: PREFIX + path, query, handler });
}

function nextHistory(slot: Slot): string {
  return String(++slot.get().history);
}

function rfc2822Date(ms: number): string {
  const d = new Date(ms);
  const days = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];
  const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
  const p = (n: number) => String(n).padStart(2, "0");
  return `${days[d.getUTCDay()]}, ${d.getUTCDate()} ${months[d.getUTCMonth()]} ${d.getUTCFullYear()} ${p(d.getUTCHours())}:${p(d.getUTCMinutes())}:${p(d.getUTCSeconds())} +0000`;
}

/** A raw message's header fields (each with its folded lines), and everything from the blank line on. */
function splitRaw(raw: string): { fields: { name: string; text: string }[]; rest: string } {
  const m = /\r?\n\r?\n/.exec(raw);
  const head = m ? raw.slice(0, m.index) : raw;
  const rest = m ? raw.slice(m.index) : "";
  const fields: { name: string; text: string }[] = [];
  for (const line of head.split(/\r?\n/)) {
    if (/^[ \t]/.test(line) && fields.length > 0) fields[fields.length - 1]!.text += `\r\n${line}`;
    else fields.push({ name: line.slice(0, Math.max(0, line.indexOf(":"))).trim().toLowerCase(), text: line });
  }
  return { fields, rest };
}

/** Gmail label ids of a mailbox message. */
export function labelIds(m: MailMessage): string[] {
  return [
    ...(m.read ? [] : ["UNREAD"]),
    ...(m.folders.includes(SENT) ? ["SENT"] : []),
    ...(m.folders.includes(INBOX) ? ["INBOX"] : []),
    ...m.labels.filter((l) => l !== "UNREAD" && l !== "SENT" && l !== "INBOX"),
  ];
}

/**
 * The account's send-as aliases as Gmail answers them now: under
 * `send_as_unverified` (scoped by the account) every accepted alias reads
 * as pending, so a send from it is rewritten. Spends a use only when the
 * account has an accepted alias.
 */
function sendAsOf(deps: Deps, account: Account, rc: RouteContext): SendAsAlias[] {
  const aliases = deps.slot.get().sendAs[accountRef(account)] ?? [];
  if (!aliases.some((a) => a.verificationStatus === "accepted")) return aliases;
  const unverified = deps.quirks.check(SEND_AS_UNVERIFIED, { account, route: `${rc.module}/${rc.route}`, caller: rc.caller }) !== undefined;
  return unverified ? aliases.map((a) => ({ ...a, verificationStatus: "pending" as const })) : aliases;
}

function registerSend(deps: Deps): void {
  const { ctx, slot, mail } = deps;
  route(deps, "messages.send", "POST", "/messages/send", [], async (rc) => {
    const { account } = caller(deps, rc, SEND_SCOPES);
    let body: unknown;
    try {
      body = await rc.request.json();
    } catch {
      throw invalidArgument("Invalid JSON payload received.");
    }
    if (body === null || typeof body !== "object" || Array.isArray(body)) throw invalidArgument("Invalid JSON payload received.");
    assertKnownFields(body, ["raw", "threadId"], "POST gmail users.messages.send");
    const { raw: rawField, threadId } = body as { raw?: unknown; threadId?: unknown };
    if (typeof rawField !== "string" || rawField === "") throw invalidArgument(RAW_REQUIRED);
    const bytes = fromBase64url(rawField);
    if (bytes === null) throw invalidArgument("Invalid value for ByteString");
    const source = new TextDecoder().decode(bytes);
    const parsed = parseMime(source);
    const addrs = (name: string) => parseAddressList(parsed.headers.filter((h) => h.name.toLowerCase() === name).map((h) => h.value).join(", "));
    const to = addrs("to");
    const cc = addrs("cc");
    const bcc = addrs("bcc");
    if (to.length + cc.length + bcc.length === 0) throw invalidArgument("Recipient address required");
    if (threadId !== undefined && (typeof threadId !== "string" || mail.search(account, { threadId }).length === 0)) throw notFound();

    // Gmail keeps a From the account can send as (itself, its aliases, a
    // verified send-as alias) and rewrites any other to the account's address.
    const given = addrs("from")[0];
    const verified = sendAsOf(deps, account, rc).filter((a) => a.verificationStatus === "accepted").map((a) => a.sendAsEmail);
    const keep = given !== undefined && [account.address, ...account.aliases, ...verified].includes(given.address);
    const from: MailAddress = keep ? given : { name: given?.name ?? (account.displayName || null), address: account.address };

    // Gmail adds Date and Message-ID when missing, and never stores Bcc in what recipients see.
    const { fields, rest } = splitRaw(source);
    const existingId = header(parsed.headers, "message-id")?.trim();
    const messageId = existingId ?? rfc822Id(ctx.ids);
    const lines = [
      ...(header(parsed.headers, "date") === undefined ? [`Date: ${rfc2822Date(ctx.clock.now())}`] : []),
      ...(existingId === undefined ? [`Message-ID: ${messageId}`] : []),
    ];
    if (!fields.some((f) => f.name === "from")) lines.push(`From: ${formatAddress(from)}`);
    let fromSeen = false;
    for (const f of fields) {
      if (f.name === "bcc" || (f.name === "from" && fromSeen)) continue;
      if (f.name === "from") {
        fromSeen = true;
        lines.push(keep ? f.text : `From: ${formatAddress(from)}`);
      } else {
        lines.push(f.text);
      }
    }
    const raw = lines.join("\r\n") + rest;
    const final = parseMime(raw);
    const summary = summarise(final);
    const inReplyTo = header(final.headers, "in-reply-to")?.trim();

    const { sent } = mail.send({
      owner: account,
      from,
      to,
      cc,
      bcc,
      replyTo: addrs("reply-to"),
      subject: decodeWords(header(final.headers, "subject") ?? ""),
      headers: final.headers,
      text: summary.text,
      html: summary.html,
      attachments: summary.attachments,
      raw,
      messageId,
      ...(typeof threadId === "string" ? { threadId } : {}),
      ...(inReplyTo ? { inReplyTo } : {}),
      meta: { gmailHistoryId: nextHistory(slot) },
    });
    // Mail to yourself also lands in the Inbox, unread.
    const stored = sent.folders.includes(INBOX) ? mail.update(account, sent.id, { read: false }) : sent;
    return json({ id: stored.id, threadId: stored.threadId, labelIds: labelIds(stored) });
  });
}

const FORMATS = ["full", "metadata", "minimal", "raw"];
const GENERATED_HEADERS = new Set(["from", "to", "cc", "bcc", "subject", "date", "message-id", "mime-version", "content-type", "content-transfer-encoding", "reply-to"]);

/** RFC 822 for a message that reached the mailbox without a raw source (another provider, a seed). */
function synthesise(m: MailMessage): string {
  const list = (as: MailAddress[]) => as.map(formatAddress).join(", ");
  const headers: MailHeader[] = [
    { name: "Date", value: rfc2822Date(m.sentAtMs) },
    { name: "Message-ID", value: m.messageId },
    { name: "From", value: formatAddress(m.from) },
    ...(m.to.length ? [{ name: "To", value: list(m.to) }] : []),
    ...(m.cc.length ? [{ name: "Cc", value: list(m.cc) }] : []),
    ...(m.replyTo.length ? [{ name: "Reply-To", value: list(m.replyTo) }] : []),
    { name: "Subject", value: m.subject },
    ...m.headers.filter((h) => !GENERATED_HEADERS.has(h.name.toLowerCase())),
  ];
  return renderRaw({ headers, text: m.text, html: m.html, attachments: m.attachments });
}

function decodedHeaders(part: MimePart): MailHeader[] {
  return part.headers.map((h) => ({ name: h.name, value: decodeWords(h.value) }));
}

/** The Gmail `payload` tree; attachment leaves take the mailbox's attachment ids in order. */
function payloadOf(part: MimePart, partId: string, attachmentIds: string[]): Record<string, unknown> {
  const base = { partId, mimeType: part.mimeType, filename: part.filename, headers: decodedHeaders(part) };
  if (part.mimeType.startsWith("multipart/")) {
    return { ...base, body: { size: 0 }, parts: part.parts.map((p, i) => payloadOf(p, partId === "" ? String(i) : `${partId}.${i}`, attachmentIds)) };
  }
  const bytes = part.body ?? new Uint8Array();
  if (isAttachment(part)) {
    const attachmentId = attachmentIds.shift();
    return { ...base, body: { ...(attachmentId === undefined ? {} : { attachmentId }), size: bytes.length } };
  }
  return { ...base, body: bytes.length === 0 ? { size: 0 } : { size: bytes.length, data: toBase64url(bytes) } };
}

function snippetOf(m: MailMessage): string {
  const plain = m.text ?? (m.html ?? "").replace(/<style[\s\S]*?<\/style>/gi, "").replace(/<[^>]*>/g, " ");
  const escapes: Record<string, string> = { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" };
  return plain.replace(/\s+/g, " ").trim().slice(0, 200).replace(/[&<>"']/g, (c) => escapes[c]!);
}

function registerRead(deps: Deps): void {
  const { ctx, mail } = deps;
  const canRead = (who: GoogleBearerIdentity) => who.scopes.some((s) => READ_SCOPES.includes(s));

  route(deps, "messages.list", "GET", "/messages", ["q", "maxResults", "pageToken", "labelIds", "includeSpamTrash"], (rc) => {
    const who = caller(deps, rc, [...READ_SCOPES, METADATA]);
    const params = rc.url.searchParams;
    const q = params.get("q");
    if (q !== null && q.trim() !== "" && !canRead(who)) throw forbidden("Metadata scope does not support 'q' parameter");
    const maxRaw = params.get("maxResults");
    if (maxRaw !== null && (!/^\d+$/.test(maxRaw) || Number(maxRaw) < 1)) throw invalidArgument(`Invalid value '${maxRaw}'. Values must be within the range: [1, 500]`);
    const max = maxRaw === null ? 100 : Math.min(500, Number(maxRaw));
    let offset = 0;
    const pageToken = params.get("pageToken");
    if (pageToken !== null) {
      const decoded = decodeToken(pageToken) as { o?: unknown } | undefined;
      if (!decoded || typeof decoded !== "object" || typeof decoded.o !== "number" || !Number.isInteger(decoded.o) || decoded.o < 0) throw invalidArgument("Invalid pageToken");
      offset = decoded.o;
    }
    const spamTrash = params.get("includeSpamTrash");
    if (spamTrash !== null && spamTrash !== "true" && spamTrash !== "false") throw invalidArgument(`Invalid value '${spamTrash}' for includeSpamTrash`);
    const wanted = params.getAll("labelIds").flatMap((l) => l.split(",")).filter((l) => l !== "");
    const matches = q === null ? () => true : compileQuery(q, ctx.clock.now());
    const hits = mail.search(who.account, { dateField: "received", where: (m) => matches(m) && wanted.every((l) => labelIds(m).includes(l)) });
    const page = hits.slice(offset, offset + max);
    if (page.length === 0) return json({ resultSizeEstimate: 0 });
    return json({
      messages: page.map((m) => ({ id: m.id, threadId: m.threadId })),
      ...(offset + max < hits.length ? { nextPageToken: encodeToken({ o: offset + max }) } : {}),
      resultSizeEstimate: hits.length,
    });
  });

  const message = (who: GoogleBearerIdentity, id: string): MailMessage => {
    if (!MESSAGE_ID.test(id)) throw invalidArgument("Invalid id value");
    const m = mail.get(who.account, id);
    if (!m) throw notFound();
    return m;
  };

  route(deps, "messages.get", "GET", "/messages/:id", ["format", "metadataHeaders"], (rc) => {
    const who = caller(deps, rc, [...READ_SCOPES, METADATA]);
    const given = rc.url.searchParams.get("format");
    const format = (given ?? "full").toLowerCase();
    if (!FORMATS.includes(format)) throw invalidArgument(`Invalid value at 'format' (type.googleapis.com/google.apps.gmail.v1.Format), "${given}"`);
    if ((format === "full" || format === "raw") && !canRead(who)) throw forbidden(`Metadata scope doesn't allow format ${format.toUpperCase()}`);
    const m = message(who, rc.params.id!);
    const raw = m.raw ?? synthesise(m);
    const rawBytes = new TextEncoder().encode(raw);
    const head = { id: m.id, threadId: m.threadId, labelIds: labelIds(m), snippet: snippetOf(m) };
    const tail = { historyId: String(m.meta.gmailHistoryId ?? "1000"), internalDate: String(m.receivedAtMs) };
    if (format === "minimal") return json({ ...head, sizeEstimate: rawBytes.length, ...tail });
    if (format === "raw") return json({ ...head, sizeEstimate: rawBytes.length, raw: toBase64url(rawBytes), ...tail });
    const root = parseMime(raw);
    if (format === "metadata") {
      const want = rc.url.searchParams.getAll("metadataHeaders").map((h) => h.toLowerCase());
      const headers = decodedHeaders(root).filter((h) => want.length === 0 || want.includes(h.name.toLowerCase()));
      return json({ ...head, payload: { partId: "", mimeType: root.mimeType, filename: "", headers }, sizeEstimate: rawBytes.length, ...tail });
    }
    return json({ ...head, payload: payloadOf(root, "", m.attachments.map((a) => a.id)), sizeEstimate: rawBytes.length, ...tail });
  });

  route(deps, "messages.attachments.get", "GET", "/messages/:messageId/attachments/:id", [], (rc) => {
    const who = caller(deps, rc, READ_SCOPES);
    const m = message(who, rc.params.messageId!);
    const a = m.attachments.find((x) => x.id === rc.params.id);
    if (!a) throw invalidArgument("Invalid attachment token");
    const bytes = base64ToBytes(a.contentBase64);
    return json({ size: bytes.length, data: toBase64url(bytes) });
  });
}

function sendAsResources(account: Account, aliases: SendAsAlias[]): Record<string, unknown>[] {
  const primary = {
    sendAsEmail: account.address,
    displayName: account.displayName ?? "",
    replyToAddress: "",
    signature: "",
    isPrimary: true,
    isDefault: !aliases.some((a) => a.isDefault),
  };
  return [primary, ...aliases.map((a) => ({ ...a }))];
}

function registerSendAs(deps: Deps): void {
  route(deps, "settings.sendAs.list", "GET", "/settings/sendAs", [], (rc) => {
    const { account } = caller(deps, rc, SETTINGS_READ_SCOPES);
    return json({ sendAs: sendAsResources(account, sendAsOf(deps, account, rc)) });
  });
  route(deps, "settings.sendAs.get", "GET", "/settings/sendAs/:sendAsEmail", [], (rc) => {
    const { account } = caller(deps, rc, SETTINGS_READ_SCOPES);
    const want = rc.params.sendAsEmail!.toLowerCase();
    const hit = sendAsResources(account, sendAsOf(deps, account, rc)).find((a) => a.sendAsEmail === want);
    if (!hit) throw notFound();
    return json(hit);
  });
}

// ---- seed -----------------------------------------------------------------

type FieldType = "string" | "boolean" | "strings" | "address" | "addresses" | "objects";

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function isAddress(v: unknown): boolean {
  if (typeof v === "string") return true;
  return isObject(v) && typeof v.address === "string" && (v.name === undefined || v.name === null || typeof v.name === "string") && Object.keys(v).every((k) => k === "name" || k === "address");
}

const TYPE_CHECKS: Record<FieldType, (v: unknown) => boolean> = {
  string: (v) => typeof v === "string",
  boolean: (v) => typeof v === "boolean",
  strings: (v) => Array.isArray(v) && v.every((s) => typeof s === "string"),
  address: isAddress,
  addresses: (v) => Array.isArray(v) && v.every(isAddress),
  objects: (v) => Array.isArray(v) && v.every(isObject),
};

function check(what: string, value: unknown, spec: Record<string, FieldType>, required: string[]): Record<string, unknown> {
  if (!isObject(value)) throw new Error(`${what} must be an object`);
  for (const key of Object.keys(value)) if (!(key in spec)) throw new Error(`${what}: unknown field ${JSON.stringify(key)}`);
  for (const key of required) if (value[key] === undefined) throw new Error(`${what}: ${key} is required`);
  for (const [key, type] of Object.entries(spec)) {
    if (value[key] !== undefined && !TYPE_CHECKS[type](value[key])) throw new Error(`${what}: ${key} has the wrong type`);
  }
  return value;
}

type AddressSeed = string | { name?: string | null; address: string };

function registerSeed(deps: Deps): void {
  const { ctx, slot, mail } = deps;
  const googleAccount = (what: string, address: unknown): Account => {
    const account = typeof address === "string" ? ctx.directory.findAccount(PROVIDER, address) : undefined;
    if (!account) throw new Error(`${what}: no Google account answers to ${String(address)}`);
    return account;
  };

  const seedSendAs = (a: unknown, i: number) => {
    const what = `gmail.sendAs[${i}]`;
    const spec: Record<string, FieldType> = {
      account: "string",
      sendAsEmail: "string",
      displayName: "string",
      replyToAddress: "string",
      signature: "string",
      isDefault: "boolean",
      treatAsAlias: "boolean",
      verificationStatus: "string",
    };
    const s = check(what, a, spec, ["account", "sendAsEmail"]);
    const account = googleAccount(what, s.account);
    const email = (s.sendAsEmail as string).trim().toLowerCase();
    if (email === account.address) throw new Error(`${what}: the primary address is always a send-as entry`);
    const status = (s.verificationStatus as string | undefined) ?? "accepted";
    if (status !== "accepted" && status !== "pending") throw new Error(`${what}: verificationStatus must be accepted or pending`);
    const list = (slot.get().sendAs[accountRef(account)] ??= []);
    if (list.some((x) => x.sendAsEmail === email)) throw new Error(`${what}: ${email} is already a send-as alias of ${account.address}`);
    const alias: SendAsAlias = {
      sendAsEmail: email,
      displayName: (s.displayName as string | undefined) ?? "",
      replyToAddress: (s.replyToAddress as string | undefined) ?? "",
      signature: (s.signature as string | undefined) ?? "",
      isDefault: (s.isDefault as boolean | undefined) ?? false,
      treatAsAlias: (s.treatAsAlias as boolean | undefined) ?? false,
      verificationStatus: status,
    };
    list.push(alias);
    return { account: account.address, ...alias };
  };

  const seedMessage = (m: unknown, i: number) => {
    const what = `gmail.messages[${i}]`;
    const spec: Record<string, FieldType> = {
      account: "string",
      labelIds: "strings",
      from: "address",
      to: "addresses",
      cc: "addresses",
      bcc: "addresses",
      subject: "string",
      text: "string",
      html: "string",
      attachments: "objects",
    };
    const s = check(what, m, spec, ["account"]);
    const account = googleAccount(what, s.account);
    const labels = (s.labelIds as string[] | undefined) ?? ["INBOX"];
    for (const l of labels) if (!SEED_LABELS.includes(l)) throw new Error(`${what}: label ${l} isn't modelled (${SEED_LABELS.join(", ")})`);
    const attachments = ((s.attachments ?? []) as unknown[]).map((a, j) => {
      const x = check(`${what}.attachments[${j}]`, a, { filename: "string", contentType: "string", contentBase64: "string", contentId: "string", inline: "boolean" }, [
        "filename",
        "contentType",
        "contentBase64",
      ]);
      return x as { filename: string; contentType: string; contentBase64: string; contentId?: string; inline?: boolean };
    });
    const stored = mail.put({
      owner: account,
      folders: [...(labels.includes("SENT") ? [SENT] : []), ...(labels.includes("INBOX") ? [INBOX] : [])],
      read: !labels.includes("UNREAD"),
      labels: labels.filter((l) => l === "STARRED" || l === "IMPORTANT"),
      ...(s.from === undefined ? {} : { from: s.from as AddressSeed }),
      to: (s.to ?? []) as AddressSeed[],
      cc: (s.cc ?? []) as AddressSeed[],
      bcc: (s.bcc ?? []) as AddressSeed[],
      subject: (s.subject as string | undefined) ?? "",
      text: (s.text as string | undefined) ?? null,
      html: (s.html as string | undefined) ?? null,
      attachments,
      meta: { gmailHistoryId: nextHistory(slot) },
    });
    return { account: account.address, id: stored.id, threadId: stored.threadId };
  };

  ctx.seedSection("gmail", (value) => {
    const f = check("gmail", value, { sendAs: "objects", messages: "objects" }, []);
    return { sendAs: ((f.sendAs ?? []) as unknown[]).map(seedSendAs), messages: ((f.messages ?? []) as unknown[]).map(seedMessage) };
  });
}
