/**
 * The Graph `message` resource both ways: a `sendMail` (or seed) message's
 * JSON parsed into the shared mailbox store's input, and a stored message
 * rendered as Graph returns it (`$select` applied).
 */

import { assertKnownFields, FakeUnimplementedError } from "../../core/errors.ts";
import type { Json } from "../../core/store.ts";
import type { AttachmentInput, MailAddress, MailAttachment, MailMessage } from "../../shared/mailbox.ts";
import { encodeToken } from "../../shared/tokens.ts";

/** A Graph-shaped refusal of the input, turned into a `graphError` by the route (or a seed error). */
export class MailInputError extends Error {
  readonly status: number;
  readonly code: string;

  // Plain fields, not parameter properties: Node's type stripping (`npm run serve`) refuses those.
  constructor(status: number, code: string, message: string) {
    super(message);
    this.status = status;
    this.code = code;
    this.name = "MailInputError";
  }
}

const invalid = (message: string) => new MailInputError(400, "ErrorInvalidRequest", message);
const badRecipients = (detail: string) => new MailInputError(400, "ErrorInvalidRecipients", `At least one recipient isn't valid., ${detail}`);

const MESSAGE_FIELDS = ["subject", "body", "toRecipients", "ccRecipients", "bccRecipients", "replyTo", "from", "attachments"] as const;
const FILE_ATTACHMENT = "#microsoft.graph.fileAttachment";
const ADDRESS = /^[^@\s]+@[^@\s]+$/;
const B64 = /^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/;

export interface Recipient {
  name: string | null;
  address: string;
}

export interface ParsedMessage {
  subject: string;
  html: string | null;
  text: string | null;
  to: Recipient[];
  cc: Recipient[];
  bcc: Recipient[];
  replyTo: Recipient[];
  from: Recipient | null;
  attachments: AttachmentInput[];
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function parseRecipient(v: unknown, where: string): Recipient {
  if (!isObject(v) || !isObject(v.emailAddress)) throw invalid(`${where}: a recipient needs an emailAddress object.`);
  assertKnownFields(v, ["emailAddress"], where);
  assertKnownFields(v.emailAddress, ["address", "name"], `${where}.emailAddress`);
  const { address, name } = v.emailAddress;
  if (typeof address !== "string") throw badRecipients("Recipient '' is not resolved. All recipients must be resolved before a message can be submitted.");
  if (name !== undefined && name !== null && typeof name !== "string") throw invalid(`${where}: emailAddress.name must be a string.`);
  const trimmed = address.trim();
  if (!ADDRESS.test(trimmed)) {
    throw badRecipients(`Recipient '${trimmed}' is not resolved. All recipients must be resolved before a message can be submitted.`);
  }
  return { name: typeof name === "string" && name !== "" ? name : null, address: trimmed.toLowerCase() };
}

function parseRecipients(v: unknown, where: string): Recipient[] {
  if (v === undefined || v === null) return [];
  if (!Array.isArray(v)) throw invalid(`${where} must be an array.`);
  return v.map((r) => parseRecipient(r, where));
}

function parseAttachment(v: unknown): AttachmentInput {
  if (!isObject(v)) throw invalid("An attachment must be an object.");
  if (v["@odata.type"] !== FILE_ATTACHMENT) {
    throw new FakeUnimplementedError({ kind: "body_field", field: "attachments", what: `attachment type ${JSON.stringify(v["@odata.type"] ?? null)} (only ${FILE_ATTACHMENT} is modelled)` });
  }
  assertKnownFields(v, ["@odata.type", "name", "contentType", "contentBytes", "isInline", "contentId"], "sendMail attachment");
  const { name, contentType, contentBytes, isInline, contentId } = v;
  if (typeof name !== "string" || name === "") throw invalid("The attachment name is required.");
  if (typeof contentBytes !== "string" || !B64.test(contentBytes)) throw invalid("The attachment contentBytes must be base64.");
  if (contentType !== undefined && contentType !== null && typeof contentType !== "string") throw invalid("The attachment contentType must be a string.");
  if (isInline !== undefined && typeof isInline !== "boolean") throw invalid("The attachment isInline must be a boolean.");
  if (contentId !== undefined && contentId !== null && typeof contentId !== "string") throw invalid("The attachment contentId must be a string.");
  return {
    filename: name,
    contentType: typeof contentType === "string" && contentType !== "" ? contentType : "application/octet-stream",
    contentBase64: contentBytes,
    contentId: typeof contentId === "string" ? contentId : null,
    inline: isInline ?? false,
  };
}

/** Parses a Graph `message` object (a `sendMail` body's or a seed entry's). */
export function parseMessage(v: unknown, where = "sendMail message"): ParsedMessage {
  if (!isObject(v)) throw invalid("The message is required.");
  assertKnownFields(v, MESSAGE_FIELDS, where);
  const subject = v.subject ?? "";
  if (typeof subject !== "string") throw invalid("The subject must be a string.");
  let html: string | null = null;
  let text: string | null = null;
  if (v.body !== undefined && v.body !== null) {
    if (!isObject(v.body)) throw invalid("The body must be an object.");
    assertKnownFields(v.body, ["contentType", "content"], `${where}.body`);
    const kind = String(v.body.contentType ?? "text").toLowerCase();
    const content = v.body.content ?? "";
    if (typeof content !== "string") throw invalid("The body content must be a string.");
    if (kind === "html") html = content;
    else if (kind === "text") text = content;
    else throw invalid(`The body contentType ${JSON.stringify(v.body.contentType)} isn't valid.`);
  }
  if (v.attachments !== undefined && v.attachments !== null && !Array.isArray(v.attachments)) throw invalid("attachments must be an array.");
  return {
    subject,
    html,
    text,
    to: parseRecipients(v.toRecipients, `${where}.toRecipients`),
    cc: parseRecipients(v.ccRecipients, `${where}.ccRecipients`),
    bcc: parseRecipients(v.bccRecipients, `${where}.bccRecipients`),
    replyTo: parseRecipients(v.replyTo, `${where}.replyTo`),
    from: v.from === undefined || v.from === null ? null : parseRecipient(v.from, `${where}.from`),
    attachments: ((v.attachments as unknown[] | undefined) ?? []).map(parseAttachment),
  };
}

/** Throws unless the message has at least one recipient. */
export function requireRecipients(m: ParsedMessage): void {
  if (m.to.length + m.cc.length + m.bcc.length === 0) throw badRecipients("A message can't be sent because it contains no recipients.");
}

// ---- rendering ----

/** Every property a rendered message carries, in Graph's order: the `$select` vocabulary. */
export const MESSAGE_PROPERTIES = [
  "id",
  "createdDateTime",
  "lastModifiedDateTime",
  "changeKey",
  "categories",
  "receivedDateTime",
  "sentDateTime",
  "hasAttachments",
  "internetMessageId",
  "subject",
  "bodyPreview",
  "importance",
  "parentFolderId",
  "conversationId",
  "conversationIndex",
  "isDeliveryReceiptRequested",
  "isReadReceiptRequested",
  "isRead",
  "isDraft",
  "inferenceClassification",
  "body",
  "sender",
  "from",
  "toRecipients",
  "ccRecipients",
  "bccRecipients",
  "replyTo",
  "flag",
] as const;

/** Graph datetimes: UTC, whole seconds, `Z`. */
export function graphDateTime(ms: number): string {
  return new Date(Math.floor(ms / 1000) * 1000).toISOString().replace(".000Z", "Z");
}

function emailAddress(a: MailAddress): Json {
  return { emailAddress: { name: a.name ?? a.address, address: a.address } };
}

/** The sender recorded on a message (send on behalf), else its `from`. */
export function senderOf(m: MailMessage): MailAddress {
  const s = m.meta.sender;
  if (s !== null && typeof s === "object" && !Array.isArray(s) && typeof s.address === "string") {
    return { name: typeof s.name === "string" ? s.name : null, address: s.address };
  }
  return m.from;
}

export function changeKeyOf(m: MailMessage): string {
  return `CQAAABYAAAA${encodeToken(m.id).slice(-24)}`;
}

/** A well-known folder's stable id in one mailbox. */
export function folderIdOf(owner: string, folder: string): string {
  return `AQMk${encodeToken([owner, folder])}`;
}

function bodyPreview(m: MailMessage): string {
  const source = m.html !== null ? m.html.replace(/<[^>]*>/g, " ") : (m.text ?? "");
  return source.replace(/\s+/g, " ").trim().slice(0, 255);
}

export function renderMessage(m: MailMessage): Record<string, Json> {
  const changeKey = changeKeyOf(m);
  const body: Json = m.html !== null ? { contentType: "html", content: m.html } : { contentType: "text", content: m.text ?? "" };
  return {
    "@odata.etag": `W/"${changeKey}"`,
    id: m.id,
    createdDateTime: graphDateTime(m.receivedAtMs),
    lastModifiedDateTime: graphDateTime(m.receivedAtMs),
    changeKey,
    categories: [...m.labels],
    receivedDateTime: graphDateTime(m.receivedAtMs),
    sentDateTime: graphDateTime(m.sentAtMs),
    hasAttachments: m.attachments.some((a) => !a.inline),
    internetMessageId: m.messageId,
    subject: m.subject,
    bodyPreview: bodyPreview(m),
    importance: "normal",
    parentFolderId: folderIdOf(m.owner, m.folders[0] ?? ""),
    conversationId: m.threadId,
    conversationIndex: encodeToken(m.threadId).slice(0, 30),
    isDeliveryReceiptRequested: false,
    isReadReceiptRequested: false,
    isRead: m.read,
    isDraft: false,
    inferenceClassification: "focused",
    body,
    sender: emailAddress(senderOf(m)),
    from: emailAddress(m.from),
    toRecipients: m.to.map(emailAddress),
    ccRecipients: m.cc.map(emailAddress),
    bccRecipients: m.bcc.map(emailAddress),
    replyTo: m.replyTo.map(emailAddress),
    flag: { flagStatus: "notFlagged" },
  };
}

/** Keeps `@odata.etag`, `id` and the selected properties (canonical names). */
export function applySelect(rendered: Record<string, Json>, select: readonly string[] | null): Record<string, Json> {
  if (select === null) return rendered;
  const out: Record<string, Json> = { "@odata.etag": rendered["@odata.etag"]!, id: rendered.id! };
  for (const p of select) out[p] = rendered[p]!;
  return out;
}

/** Parses `$select` into canonical property names; null when absent. */
export function parseSelect(raw: string | null): string[] | null {
  if (raw === null) return null;
  const out: string[] = [];
  for (const name of raw.split(",").map((s) => s.trim()).filter(Boolean)) {
    const canonical = MESSAGE_PROPERTIES.find((p) => p.toLowerCase() === name.toLowerCase());
    if (canonical === undefined) {
      throw new MailInputError(400, "RequestBroker--ParseUri", `Could not find a property named '${name}' on type 'microsoft.graph.message'.`);
    }
    if (!out.includes(canonical)) out.push(canonical);
  }
  return out;
}

export function renderAttachment(a: MailAttachment, m: MailMessage): Record<string, Json> {
  return {
    "@odata.type": FILE_ATTACHMENT,
    "@odata.mediaContentType": a.contentType,
    id: a.id,
    lastModifiedDateTime: graphDateTime(m.receivedAtMs),
    name: a.filename,
    contentType: a.contentType,
    size: a.size,
    isInline: a.inline,
    contentId: a.contentId,
    contentLocation: null,
    contentBytes: a.contentBase64,
  };
}
