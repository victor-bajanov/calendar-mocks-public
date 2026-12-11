/**
 * SMTP2GO's transactional send, `POST api.smtp2go.com/v3/email/send`, modelled
 * on SMTP2GO's documented wire format: a JSON body with `sender`, `to`, `cc`,
 * `bcc`, `subject`, `text_body`, `html_body`, `custom_headers` and
 * `attachments` (`{filename, fileblob, mimetype}`), authenticated by the
 * `X-Smtp2go-Api-Key` header or the body's `api_key`.
 *
 * Seed section `smtp2go: {apiKeys: ["api-..."]}`. A send with a seeded key
 * answers `200 {request_id, data: {succeeded, failed, failures, email_id}}`;
 * a malformed recipient address counts as failed (named in `failures`) while
 * the rest go out, as SMTP2GO can answer 200 with failures. SMTP2GO is a
 * third-party sender, so nothing is filed in anyone's Sent folder: each
 * recipient (to, cc or bcc) that is a fake account on any provider gets an
 * Inbox copy in the shared mailboxes, so a test reads it through Gmail or
 * Graph mail. Every accepted send is journaled in the `smtp2go` outbox.
 *
 * Errors: a missing or unseeded key is `401` with `error_code`
 * `E_ApiResponseCodes.API_KEY_INVALID`; a payload missing its sender,
 * recipients or body (or with a bad attachment or forbidden header) is `400`
 * `E_ApiResponseCodes.NON_VALIDATING_IN_PAYLOAD` with
 * `field_validation_errors`. SMTP2GO documents neither status, so both
 * shapes follow its documented error envelope. Unmodelled fields
 * (templates, scheduling, `fastaccept`, inlines, attachment URLs) are 501s.
 */

import { assertKnownFields, FakeHttpError, FakeUnimplementedError, json } from "../../core/errors.ts";
import { ALPHABETS } from "../../core/ids.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import type { Account } from "../../core/store.ts";
import { INBOX, mailboxes, type AttachmentInput, type MailAddress, type MailHeader } from "../../shared/mailbox.ts";

export const SMTP2GO_HOST = "api.smtp2go.com";
const WHERE = `POST ${SMTP2GO_HOST}/v3/email/send`;
const FIELDS = ["api_key", "sender", "to", "cc", "bcc", "subject", "text_body", "html_body", "custom_headers", "attachments"];
const MAX_RECIPIENTS = 100;
const FORBIDDEN_HEADERS = new Set(["content-type", "content-transfer-encoding", "mime-version"]);
const ADDRESS = /^[^\s@<>,;"]+@[^\s@<>,;"]+\.[^\s@<>,;"]+$/;
const BASE64 = /^(?:[A-Za-z0-9+\/]{4})*(?:[A-Za-z0-9+\/]{2}==|[A-Za-z0-9+\/]{3}=)?$/;

export interface Smtp2goSend {
  requestId: string;
  emailId: string;
  atMs: number;
  sender: MailAddress;
  to: string[];
  cc: string[];
  bcc: string[];
  subject: string;
  text: string | null;
  html: string | null;
  headers: MailHeader[];
  attachments: { filename: string; contentType: string }[];
  /** Recipient addresses that reached a fake account's Inbox. */
  delivered: string[];
  failures: string[];
}

interface Smtp2goState {
  apiKeys: string[];
  sends: Smtp2goSend[];
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

/** `Name <addr>` or a bare address; null when it isn't one. */
function parseMailbox(raw: string): MailAddress | null {
  const s = raw.trim();
  const angled = /^(.*)<([^<>]*)>$/.exec(s);
  const name = angled ? angled[1]!.trim().replace(/^"(.*)"$/, "$1") : "";
  const address = (angled ? angled[2]! : s).trim().toLowerCase();
  if (!ADDRESS.test(address)) return null;
  return { name: name === "" ? null : name, address };
}

function setupSmtp2go(ctx: ModuleContext): void {
  const slot = ctx.state<Smtp2goState>("state", { init: () => ({ apiKeys: [], sends: [] }) });
  const mail = mailboxes(ctx);

  const envelope = (status: number, data: Record<string, unknown>) =>
    new FakeHttpError(status, { request_id: ctx.ids.uuid("smtp2go.request"), data });
  const invalid = (errors: Record<string, string>) =>
    envelope(400, {
      error_code: "E_ApiResponseCodes.NON_VALIDATING_IN_PAYLOAD",
      error: "An error occurred processing the payload",
      field_validation_errors: errors,
    });

  const recipients = (body: Record<string, unknown>, field: string, errors: Record<string, string>): string[] => {
    const v = body[field];
    if (v === undefined) return [];
    if (!Array.isArray(v) || v.some((x) => typeof x !== "string")) {
      errors[field] = `${field} must be an array of strings`;
      return [];
    }
    if (v.length > MAX_RECIPIENTS) errors[field] = `${field} takes at most ${MAX_RECIPIENTS} recipients`;
    return v as string[];
  };

  ctx.route({
    name: "email.send",
    method: "POST",
    host: SMTP2GO_HOST,
    path: "/v3/email/send",
    handler: async ({ request }) => {
      let body: unknown;
      try {
        body = await request.json();
      } catch {
        body = undefined;
      }
      if (!isObject(body)) throw invalid({ body: "the request body must be a JSON object" });
      assertKnownFields(body, FIELDS, WHERE);

      const key = request.headers.get("x-smtp2go-api-key") ?? (typeof body.api_key === "string" ? body.api_key : null);
      const state = slot.get();
      if (key === null || !state.apiKeys.includes(key)) {
        throw envelope(401, { error_code: "E_ApiResponseCodes.API_KEY_INVALID", error: "The API key is missing or invalid" });
      }

      const errors: Record<string, string> = {};
      const sender = typeof body.sender === "string" ? parseMailbox(body.sender) : null;
      if (sender === null) errors.sender = "sender must be an email address, optionally as Name <address>";
      const to = recipients(body, "to", errors);
      if (to.length === 0 && errors.to === undefined) errors.to = "to needs at least one recipient";
      const cc = recipients(body, "cc", errors);
      const bcc = recipients(body, "bcc", errors);
      for (const f of ["subject", "text_body", "html_body"]) {
        if (body[f] !== undefined && typeof body[f] !== "string") errors[f] = `${f} must be a string`;
      }
      const text = typeof body.text_body === "string" ? body.text_body : null;
      const html = typeof body.html_body === "string" ? body.html_body : null;
      if (text === null && html === null) errors.body = "one of text_body or html_body is required";

      const headers: MailHeader[] = [];
      if (body.custom_headers !== undefined) {
        if (!Array.isArray(body.custom_headers)) errors.custom_headers = "custom_headers must be an array";
        else
          body.custom_headers.forEach((h, i) => {
            if (!isObject(h) || typeof h.header !== "string" || typeof h.value !== "string") {
              errors[`custom_headers[${i}]`] = "needs string header and value";
            } else if (FORBIDDEN_HEADERS.has(h.header.toLowerCase())) {
              errors[`custom_headers[${i}]`] = `${h.header} can't be set as a custom header`;
            } else headers.push({ name: h.header, value: h.value });
          });
      }

      const attachments: AttachmentInput[] = [];
      if (body.attachments !== undefined) {
        if (!Array.isArray(body.attachments)) errors.attachments = "attachments must be an array";
        else
          body.attachments.forEach((a, i) => {
            assertKnownFields(a, ["filename", "fileblob", "mimetype", "url"], `${WHERE} attachments[${i}]`);
            if (isObject(a) && a.url !== undefined) {
              throw new FakeUnimplementedError({ kind: "body_field", field: "url", what: `attachment url on ${WHERE}` });
            }
            if (!isObject(a) || typeof a.filename !== "string" || typeof a.fileblob !== "string" || !BASE64.test(a.fileblob) || (a.mimetype !== undefined && typeof a.mimetype !== "string")) {
              errors[`attachments[${i}]`] = "needs a string filename and a base64 fileblob";
              return;
            }
            attachments.push({ filename: a.filename, contentType: (a.mimetype as string | undefined) ?? "application/octet-stream", contentBase64: a.fileblob });
          });
      }
      if (Object.keys(errors).length > 0) throw invalid(errors);

      const subject = typeof body.subject === "string" ? body.subject : "";
      const parsed = (list: string[]) => list.map((raw) => ({ raw, mailbox: parseMailbox(raw) }));
      const all = [...parsed(to), ...parsed(cc), ...parsed(bcc)];
      const failures = all.filter((r) => r.mailbox === null).map((r) => r.raw);
      const good = (list: string[]) => parsed(list).flatMap((r) => (r.mailbox ? [r.mailbox] : []));

      const messageId = `<${ctx.ids.token("smtp2go.messageId", { length: 20, alphabet: ALPHABETS.base64url })}@smtp.example.test>`;
      const delivered: string[] = [];
      const reached = new Set<Account>();
      for (const r of all) {
        if (r.mailbox === null) continue;
        for (const account of ctx.directory.findAccounts(r.mailbox.address)) {
          if (reached.has(account)) continue;
          mail.put({
              owner: account,
              folders: [INBOX],
              read: false,
              from: sender!,
              to: good(to),
              cc: good(cc),
              bcc: [],
              subject,
              text,
              html,
              headers,
              attachments,
              messageId,
            });
          reached.add(account);
          if (!delivered.includes(r.mailbox.address)) delivered.push(r.mailbox.address);
        }
      }

      const requestId = ctx.ids.uuid("smtp2go.request");
      const t = (n: number) => ctx.ids.token("smtp2go.emailId", { length: n, alphabet: ALPHABETS.alphanumeric });
      const emailId = `${t(6)}-${t(10)}-${t(3)}`;
      state.sends.push({
        requestId,
        emailId,
        atMs: ctx.clock.now(),
        sender: sender!,
        to: [...to],
        cc: [...cc],
        bcc: [...bcc],
        subject,
        text,
        html,
        headers,
        attachments: attachments.map((a) => ({ filename: a.filename, contentType: a.contentType })),
        delivered,
        failures,
      });
      return json({ request_id: requestId, data: { succeeded: all.length - failures.length, failed: failures.length, failures, email_id: emailId } });
    },
  });

  ctx.seedSection("smtp2go", (value) => {
    if (!isObject(value)) throw new Error("smtp2go must be an object");
    for (const key of Object.keys(value)) if (key !== "apiKeys") throw new Error(`smtp2go: unknown field ${JSON.stringify(key)}`);
    const keys = value.apiKeys ?? [];
    if (!Array.isArray(keys) || keys.some((k) => typeof k !== "string" || k === "")) throw new Error("smtp2go.apiKeys must be an array of non-empty strings");
    const state = slot.get();
    for (const k of keys as string[]) if (!state.apiKeys.includes(k)) state.apiKeys.push(k);
    return { apiKeys: keys.length };
  });

  ctx.outbox("smtp2go", () => structuredClone(slot.get().sends));
}

/** The SMTP2GO send module. Optional: mount it alongside the provider modules. */
export const smtp2go = defineModule({ name: "smtp2go", setup: setupSmtp2go });
