/**
 * Just enough RFC 822 / MIME for a Gmail fake: parse a raw message into a
 * part tree (headers unfolded, bodies decoded from base64 or
 * quoted-printable), decode RFC 2047 encoded words, parse address lists,
 * pull out the text, HTML and attachments, and render a structured message
 * back to RFC 822 (for mail that reached a Gmail mailbox without a raw
 * source, e.g. from another provider's module or a seed).
 *
 * Runtime-neutral: `TextEncoder`/`TextDecoder`, `atob`/`btoa`, no Node APIs.
 */

import type { MailHeader } from "../../shared/mailbox.ts";

export interface MimePart {
  /** Unfolded, as written (encoded words left in place). */
  headers: MailHeader[];
  /** Lowercased `type/subtype`. */
  mimeType: string;
  /** Content-Type parameters, names lowercased. */
  params: Record<string, string>;
  /** `Content-Disposition` type, lowercased, or "" when absent. */
  disposition: string;
  /** Decoded filename, "" when the part has none. */
  filename: string;
  /** Decoded content of a leaf; null for a multipart. */
  body: Uint8Array | null;
  parts: MimePart[];
}

export interface AttachmentSummary {
  filename: string;
  contentType: string;
  contentBase64: string;
  contentId: string | null;
  inline: boolean;
}

export interface MimeSummary {
  text: string | null;
  html: string | null;
  attachments: AttachmentSummary[];
}

const utf8 = new TextEncoder();

export function header(headers: readonly MailHeader[], name: string): string | undefined {
  const lower = name.toLowerCase();
  return headers.find((h) => h.name.toLowerCase() === lower)?.value;
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = "";
  for (let i = 0; i < bytes.length; i += 0x8000) binary += String.fromCharCode(...bytes.subarray(i, i + 0x8000));
  return btoa(binary);
}

export function base64ToBytes(b64: string): Uint8Array {
  const clean = b64.replace(/[\s]/g, "").replace(/-/g, "+").replace(/_/g, "/");
  const padded = clean + "=".repeat((4 - (clean.length % 4)) % 4);
  return Uint8Array.from(atob(padded), (c) => c.charCodeAt(0));
}

function decodeCharset(bytes: Uint8Array, charset: string | undefined): string {
  try {
    return new TextDecoder((charset ?? "utf-8").toLowerCase()).decode(bytes);
  } catch {
    return new TextDecoder("utf-8").decode(bytes);
  }
}

function concat(chunks: Uint8Array[]): Uint8Array {
  const out = new Uint8Array(chunks.reduce((n, c) => n + c.length, 0));
  let at = 0;
  for (const c of chunks) {
    out.set(c, at);
    at += c.length;
  }
  return out;
}

function decodeQuotedPrintable(text: string, header: boolean): Uint8Array {
  const out: number[] = [];
  const src = header ? text.replace(/_/g, " ") : text.replace(/=\r?\n/g, "");
  for (let i = 0; i < src.length; i++) {
    const c = src[i]!;
    if (c === "=" && /^[0-9A-Fa-f]{2}$/.test(src.slice(i + 1, i + 3))) {
      out.push(parseInt(src.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      out.push(...utf8.encode(c));
    }
  }
  return Uint8Array.from(out);
}

const ENCODED_WORD = /=\?([^?\s]+)\?([BbQq])\?([^?\s]*)\?=/g;

/** Decodes RFC 2047 encoded words; whitespace between adjacent words is dropped. */
export function decodeWords(value: string): string {
  let out = "";
  let last = 0;
  let pending: { charset: string; bytes: Uint8Array[] } | null = null;
  const flush = () => {
    if (pending) out += decodeCharset(concat(pending.bytes), pending.charset);
    pending = null;
  };
  for (const m of value.matchAll(ENCODED_WORD)) {
    const between = value.slice(last, m.index);
    const charset = m[1]!.split("*")[0]!.toLowerCase();
    const bytes = m[2]!.toUpperCase() === "B" ? base64ToBytes(m[3]!) : decodeQuotedPrintable(m[3]!, true);
    const p = pending as { charset: string; bytes: Uint8Array[] } | null;
    if (p !== null && /^\s*$/.test(between) && p.charset === charset) {
      p.bytes.push(bytes);
    } else {
      if (!(pending !== null && /^\s*$/.test(between))) {
        flush();
        out += between;
      } else {
        flush();
      }
      pending = { charset, bytes: [bytes] };
    }
    last = m.index + m[0].length;
  }
  flush();
  return out + value.slice(last);
}

/** Encodes a header value as one RFC 2047 B word when it isn't ASCII. */
export function encodeWord(value: string): string {
  if (/^[\x00-\x7F]*$/.test(value)) return value;
  return `=?UTF-8?B?${bytesToBase64(utf8.encode(value))}?=`;
}

function splitParams(value: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  for (let i = 0; i < value.length; i++) {
    const c = value[i]!;
    if (c === '"' && value[i - 1] !== "\\") quoted = !quoted;
    if (c === ";" && !quoted) {
      out.push(cur);
      cur = "";
    } else {
      cur += c;
    }
  }
  out.push(cur);
  return out.map((s) => s.trim()).filter((s) => s !== "");
}

function unquote(v: string): string {
  return v.startsWith('"') && v.endsWith('"') && v.length >= 2 ? v.slice(1, -1).replace(/\\(.)/g, "$1") : v;
}

/** `type/subtype; a=b` as the lowercased value and its parameters (RFC 2231 `name*=charset''pct` decoded). */
export function parseStructured(value: string | undefined): { value: string; params: Record<string, string> } {
  const [first = "", ...rest] = splitParams(value ?? "");
  const params: Record<string, string> = {};
  for (const p of rest) {
    const eq = p.indexOf("=");
    if (eq < 0) continue;
    const name = p.slice(0, eq).trim().toLowerCase();
    const raw = unquote(p.slice(eq + 1).trim());
    if (name.endsWith("*")) {
      const m = /^([^']*)'[^']*'(.*)$/.exec(raw);
      params[name.slice(0, -1)] = m ? decodeCharset(percentBytes(m[2]!), m[1] || "utf-8") : raw;
    } else {
      params[name] = decodeWords(raw);
    }
  }
  return { value: first.toLowerCase(), params };
}

function percentBytes(s: string): Uint8Array {
  const out: number[] = [];
  for (let i = 0; i < s.length; i++) {
    if (s[i] === "%" && /^[0-9A-Fa-f]{2}$/.test(s.slice(i + 1, i + 3))) {
      out.push(parseInt(s.slice(i + 1, i + 3), 16));
      i += 2;
    } else {
      out.push(...utf8.encode(s[i]!));
    }
  }
  return Uint8Array.from(out);
}

function parseHeaders(lines: string[]): MailHeader[] {
  const headers: MailHeader[] = [];
  for (const line of lines) {
    if (/^[ \t]/.test(line) && headers.length > 0) {
      headers[headers.length - 1]!.value += line;
      continue;
    }
    const colon = line.indexOf(":");
    if (colon <= 0) continue;
    headers.push({ name: line.slice(0, colon).trim(), value: line.slice(colon + 1).trim() });
  }
  for (const h of headers) h.value = h.value.replace(/^\s+/, "");
  return headers;
}

function decodeBody(content: string, encoding: string): Uint8Array {
  switch (encoding) {
    case "base64":
      return base64ToBytes(content);
    case "quoted-printable":
      return decodeQuotedPrintable(content, false);
    default:
      return utf8.encode(content);
  }
}

/** Parses an RFC 822 message (or a MIME entity) into a part tree. */
export function parseMime(raw: string): MimePart {
  const lines = raw.split(/\r?\n/);
  const blank = lines.indexOf("");
  const headerLines = blank < 0 ? lines : lines.slice(0, blank);
  const bodyLines = blank < 0 ? [] : lines.slice(blank + 1);
  const headers = parseHeaders(headerLines);
  const ct = parseStructured(header(headers, "content-type") ?? "text/plain");
  const mimeType = ct.value.includes("/") ? ct.value : "text/plain";
  const cd = parseStructured(header(headers, "content-disposition"));
  const filename = cd.params.filename ?? ct.params.name ?? "";
  const part: MimePart = { headers, mimeType, params: ct.params, disposition: cd.value, filename, body: null, parts: [] };
  const boundary = ct.params.boundary;
  if (mimeType.startsWith("multipart/") && boundary) {
    let current: string[] | null = null;
    for (const line of bodyLines) {
      const trimmed = line.replace(/[ \t]+$/, "");
      if (trimmed === `--${boundary}` || trimmed === `--${boundary}--`) {
        if (current !== null) part.parts.push(parseMime(current.join("\r\n")));
        current = trimmed.endsWith("--") && trimmed === `--${boundary}--` ? null : [];
        if (current === null) break;
        continue;
      }
      if (current !== null) current.push(line);
    }
    return part;
  }
  const encoding = (header(headers, "content-transfer-encoding") ?? "7bit").trim().toLowerCase();
  part.body = decodeBody(bodyLines.join("\r\n"), encoding);
  return part;
}

/** A leaf Gmail treats as an attachment: it has a filename, or says it is one. */
export function isAttachment(part: MimePart): boolean {
  return part.parts.length === 0 && !part.mimeType.startsWith("multipart/") && (part.filename !== "" || part.disposition === "attachment");
}

/** Leaves in depth-first order. */
export function leaves(part: MimePart): MimePart[] {
  if (part.mimeType.startsWith("multipart/")) return part.parts.flatMap(leaves);
  return [part];
}

export function partText(part: MimePart): string {
  return decodeCharset(part.body ?? new Uint8Array(), part.params.charset);
}

/** The first text and HTML bodies and every attachment, in tree order. */
export function summarise(root: MimePart): MimeSummary {
  const out: MimeSummary = { text: null, html: null, attachments: [] };
  for (const leaf of leaves(root)) {
    if (isAttachment(leaf)) {
      const cid = header(leaf.headers, "content-id");
      out.attachments.push({
        filename: leaf.filename,
        contentType: leaf.mimeType,
        contentBase64: bytesToBase64(leaf.body ?? new Uint8Array()),
        contentId: cid === undefined ? null : cid.trim().replace(/^<|>$/g, ""),
        inline: leaf.disposition === "inline",
      });
    } else if (leaf.mimeType === "text/plain" && out.text === null) {
      out.text = partText(leaf);
    } else if (leaf.mimeType === "text/html" && out.html === null) {
      out.html = partText(leaf);
    }
  }
  return out;
}

function splitList(value: string): string[] {
  const out: string[] = [];
  let cur = "";
  let quoted = false;
  let angle = 0;
  for (let i = 0; i < value.length; i++) {
    const c = value[i]!;
    if (c === '"' && value[i - 1] !== "\\") quoted = !quoted;
    else if (!quoted && c === "<") angle++;
    else if (!quoted && c === ">") angle = Math.max(0, angle - 1);
    if (c === "," && !quoted && angle === 0) {
      out.push(cur);
      cur = "";
    } else {
      cur += c;
    }
  }
  out.push(cur);
  return out.map((s) => s.trim()).filter((s) => s !== "");
}

/** Parses an address-list header value; addresses lowercased, names decoded. */
export function parseAddressList(value: string): { name: string | null; address: string }[] {
  const out: { name: string | null; address: string }[] = [];
  for (let item of splitList(value)) {
    // A group ("Team: a@x, b@y;") contributes its members.
    const group = /^[^"<]*?:(.*?);?$/.exec(item);
    if (group && !item.includes("<") && !/^[^:]*@/.test(item)) item = group[1]!.trim();
    if (item === "") continue;
    const angle = /^(.*)<([^>]*)>\s*$/.exec(item);
    if (angle) {
      const name = decodeWords(unquote(angle[1]!.trim())).trim();
      out.push({ name: name === "" ? null : name, address: angle[2]!.trim().toLowerCase() });
    } else {
      out.push({ name: null, address: item.replace(/\(.*\)/g, "").trim().toLowerCase() });
    }
  }
  return out;
}

/** `Name <addr>` with the name quoted or encoded as needed. */
export function formatAddress(a: { name: string | null; address: string }): string {
  if (a.name === null || a.name === "") return a.address;
  const name = /^[\x00-\x7F]*$/.test(a.name) ? (/[(),.:;<>@[\]\\"]/.test(a.name) ? `"${a.name.replace(/(["\\])/g, "\\$1")}"` : a.name) : encodeWord(a.name);
  return `${name} <${a.address}>`;
}

function fold76(b64: string): string {
  return b64.match(/.{1,76}/g)?.join("\r\n") ?? "";
}

function textPart(type: string, content: string): string[] {
  return [`Content-Type: ${type}; charset="UTF-8"`, "Content-Transfer-Encoding: base64", "", fold76(bytesToBase64(utf8.encode(content)))];
}

/**
 * Renders a structured message as RFC 822: `headers` verbatim (a non-ASCII
 * `Subject` encoded), then the body: one text part, a multipart/alternative
 * of text and HTML, wrapped in multipart/mixed when there are attachments.
 */
export function renderRaw(message: { headers: MailHeader[]; text: string | null; html: string | null; attachments: AttachmentSummary[] }): string {
  const heads = message.headers.map((h) => `${h.name}: ${h.name.toLowerCase() === "subject" ? encodeWord(h.value) : h.value}`);
  const bodies: string[][] = [];
  if (message.text !== null) bodies.push(textPart("text/plain", message.text));
  if (message.html !== null) bodies.push(textPart("text/html", message.html));
  if (bodies.length === 0) bodies.push(textPart("text/plain", ""));
  const core = bodies.length === 1 ? bodies[0]! : ['Content-Type: multipart/alternative; boundary="=_alt"', "", ...bodies.flatMap((b) => ["--=_alt", ...b]), "--=_alt--"];
  let body = core;
  if (message.attachments.length > 0) {
    const atts = message.attachments.map((a) => [
      `Content-Type: ${a.contentType}; name="${a.filename}"`,
      `Content-Disposition: ${a.inline ? "inline" : "attachment"}; filename="${a.filename}"`,
      ...(a.contentId === null ? [] : [`Content-ID: <${a.contentId}>`]),
      "Content-Transfer-Encoding: base64",
      "",
      fold76(a.contentBase64),
    ]);
    body = ['Content-Type: multipart/mixed; boundary="=_mix"', "", "--=_mix", ...core, ...atts.flatMap((a) => ["--=_mix", ...a]), "--=_mix--"];
  }
  return [...heads, "MIME-Version: 1.0", ...body].join("\r\n");
}
