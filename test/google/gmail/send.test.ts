import { describe, expect, it } from "vitest";
import { accountRef } from "../../../src/index.ts";
import {
  ANN,
  BASE,
  BOB,
  GMAIL_READONLY,
  GMAIL_SEND,
  ICS,
  MEG,
  alternative,
  auth,
  b64url,
  getMessage,
  listIds,
  send,
  sendOk,
  setup,
  token,
  unb64url,
  withIcs,
} from "./helpers.ts";

const header = (msg: Record<string, any>, name: string) =>
  (msg.payload.headers as { name: string; value: string }[]).find((h) => h.name.toLowerCase() === name.toLowerCase())?.value;

describe("users.messages.send", () => {
  it("accepts a raw multipart/alternative message and files it in the sender's Sent", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const res = await sendOk(fake, t, alternative({ from: ANN, to: BOB, subject: "=?UTF-8?B?UmVwb3J0IOKAlCB3ZWVr?=", text: "plain body", html: "<p>html body</p>" }));
    expect(res.id).toMatch(/^[0-9a-f]{16}$/);
    expect(res.threadId).toMatch(/^[0-9a-f]{16}$/);
    expect(res.labelIds).toEqual(["SENT"]);

    const msg = await getMessage(fake, t, res.id);
    expect(msg.id).toBe(res.id);
    expect(msg.threadId).toBe(res.threadId);
    expect(msg.labelIds).toEqual(["SENT"]);
    expect(msg.internalDate).toBe(String(Date.UTC(2026, 0, 6, 10)));
    expect(typeof msg.historyId).toBe("string");
    expect(msg.snippet).toBe("plain body");
    expect(msg.sizeEstimate).toBeGreaterThan(0);
    expect(header(msg, "Subject")).toBe("Report — week");
    expect(header(msg, "To")).toBe(BOB);
    expect(header(msg, "From")).toBe(ANN);
    expect(header(msg, "Message-ID")).toMatch(/^<.+@mail\.gmail\.com>$/);
    expect(header(msg, "Date")).toBe("Tue, 6 Jan 2026 10:00:00 +0000");
    expect(msg.payload).toMatchObject({ partId: "", mimeType: "multipart/alternative", filename: "", body: { size: 0 } });
    expect(msg.payload.parts.map((p: any) => [p.partId, p.mimeType])).toEqual([
      ["0", "text/plain"],
      ["1", "text/html"],
    ]);
    expect(unb64url(msg.payload.parts[0].body.data)).toBe("plain body");
    expect(msg.payload.parts[0].body.size).toBe(10);
    expect(unb64url(msg.payload.parts[1].body.data)).toBe("<p>html body</p>");
  });

  it("is found by a typical Sent search: in:sent to: subject:\"…\" after:<epoch s>", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const { id } = await sendOk(fake, t, alternative({ from: ANN, to: BOB, subject: "Your link", text: "https://app.example.test/link?x=1", html: "<a href=\"https://app.example.test/link?x=1\">go</a>" }));
    const after = Math.floor(Date.UTC(2026, 0, 6, 9, 59) / 1000);
    expect(await listIds(fake, t, `in:sent to:${BOB} subject:"Your link" after:${after}`)).toEqual([id]);
    expect(await listIds(fake, t, `in:sent to:${BOB} subject:"Your link" after:${after + 120}`)).toEqual([]);
    expect(await listIds(fake, t, `in:sent to:someone@example.test subject:"Your link" after:${after}`)).toEqual([]);
    expect(await listIds(fake, t, `in:inbox to:${BOB}`)).toEqual([]);
  });

  it("delivers to every recipient that is a fake account, on any provider", async () => {
    const { fake, mail } = await setup();
    const t = await token(fake, ANN);
    await sendOk(fake, t, alternative({ from: ANN, to: `Bob <${BOB}>, ${MEG}, outsider@example.org`, subject: "Hello", text: "t", html: "<p>h</p>" }));
    const bob = await token(fake, BOB, [GMAIL_READONLY]);
    const [inboxId] = await listIds(fake, bob, `in:inbox from:${ANN}`);
    const got = await getMessage(fake, bob, inboxId!);
    expect(got.labelIds).toEqual(["UNREAD", "INBOX"]);
    expect(header(got, "Subject")).toBe("Hello");
    const meg = fake.store.directory.findAccount("microsoft", MEG)!;
    expect(mail.search(accountRef(meg), { folder: "inbox" }).map((m) => [m.subject, m.text, m.html])).toEqual([["Hello", "t", "<p>h</p>"]]);
  });

  it("keeps attachments (an ICS) retrievable by attachmentId", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const { id } = await sendOk(fake, t, withIcs({ from: ANN, to: BOB, subject: "Booked" }));
    const msg = await getMessage(fake, t, id);
    expect(msg.payload.mimeType).toBe("multipart/mixed");
    const [alt, ics] = msg.payload.parts;
    expect(alt.partId).toBe("0");
    expect(alt.parts.map((p: any) => p.partId)).toEqual(["0.0", "0.1"]);
    expect(ics).toMatchObject({ partId: "1", mimeType: "text/calendar", filename: "invite.ics" });
    expect(ics.body.data).toBeUndefined();
    expect(ics.body.size).toBe(Buffer.byteLength(ICS));
    const res = await fake.fetch(`${BASE}/messages/${id}/attachments/${ics.body.attachmentId}`, auth(t));
    expect(res.status).toBe(200);
    const body = (await res.json()) as { size: number; data: string };
    expect(body.size).toBe(Buffer.byteLength(ICS));
    expect(unb64url(body.data)).toBe(ICS);
    expect(await listIds(fake, t, "has:attachment")).toEqual([id]);
  });

  it("keeps a From that is a verified send-as alias, and rewrites any other From to the account", async () => {
    const { fake } = await setup({
      gmail: {
        sendAs: [
          { account: ANN, sendAsEmail: "boss@example.test", displayName: "The Boss", verificationStatus: "accepted" },
          { account: ANN, sendAsEmail: "pending@example.test", verificationStatus: "pending" },
        ],
      },
    });
    const t = await token(fake, ANN);
    const kept = await sendOk(fake, t, alternative({ from: "The Boss <boss@example.test>", to: BOB, subject: "a", text: "t", html: "h" }));
    expect(header(await getMessage(fake, t, kept.id), "From")).toBe("The Boss <boss@example.test>");
    const rewritten = await sendOk(fake, t, alternative({ from: "Pending <pending@example.test>", to: BOB, subject: "b", text: "t", html: "h" }));
    expect(header(await getMessage(fake, t, rewritten.id), "From")).toBe("Pending <ann@example.test>");
    const missing = await sendOk(fake, t, alternative({ to: BOB, subject: "c", text: "t", html: "h" }));
    expect(header(await getMessage(fake, t, missing.id), "From")).toBe("Ann Example <ann@example.test>");
    const bob = await token(fake, BOB, [GMAIL_READONLY]);
    expect(await listIds(fake, bob, "from:boss@example.test")).toHaveLength(1);
    expect(await listIds(fake, bob, "from:pending@example.test")).toHaveLength(0);
  });

  it("files mail to yourself once, labelled SENT and INBOX", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const res = await sendOk(fake, t, alternative({ from: ANN, to: ANN, subject: "self", text: "t", html: "h" }));
    expect(res.labelIds).toEqual(["UNREAD", "SENT", "INBOX"]);
    expect(await listIds(fake, t, "subject:self")).toEqual([res.id]);
  });

  it("threads a reply by threadId and In-Reply-To", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const first = await sendOk(fake, t, alternative({ from: ANN, to: BOB, subject: "topic", text: "t", html: "h" }));
    const reply = await send(fake, t, alternative({ from: ANN, to: BOB, subject: "Re: topic", text: "t", html: "h" }), { threadId: first.threadId });
    expect(((await reply.json()) as { threadId: string }).threadId).toBe(first.threadId);
    const unknown = await send(fake, t, alternative({ from: ANN, to: BOB, subject: "x", text: "t", html: "h" }), { threadId: "ffffffffffffffff" });
    expect(unknown.status).toBe(404);
  });

  it("is served on www.googleapis.com and for the account's own address as userId", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const body = JSON.stringify({ raw: b64url(alternative({ to: BOB, subject: "s", text: "t", html: "h" })) });
    const init = auth(t, { method: "POST", headers: { "content-type": "application/json" }, body });
    expect((await fake.fetch("https://www.googleapis.com/gmail/v1/users/me/messages/send", init)).status).toBe(200);
    expect((await fake.fetch(`https://gmail.googleapis.com/gmail/v1/users/${ANN}/messages/send`, init)).status).toBe(200);
    const other = await fake.fetch(`https://gmail.googleapis.com/gmail/v1/users/${BOB}/messages/send`, init);
    expect(other.status).toBe(403);
    expect(await other.json()).toMatchObject({ error: { code: 403, message: `Delegation denied for ${ANN}`, status: "PERMISSION_DENIED" } });
  });

  it("answers Google's errors: no raw, no recipient, wrong scope, no token", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const noRaw = await fake.fetch(`${BASE}/messages/send`, auth(t, { method: "POST", headers: { "content-type": "application/json" }, body: "{}" }));
    expect(noRaw.status).toBe(400);
    expect(await noRaw.json()).toEqual({
      error: {
        code: 400,
        message: "'raw' RFC822 payload message string or uploading message via /upload/* URL required",
        errors: [{ message: "'raw' RFC822 payload message string or uploading message via /upload/* URL required", domain: "global", reason: "invalidArgument" }],
        status: "INVALID_ARGUMENT",
      },
    });
    const noTo = await send(fake, t, "Subject: x\r\n\r\nbody");
    expect(noTo.status).toBe(400);
    expect(await noTo.json()).toMatchObject({ error: { code: 400, message: "Recipient address required", status: "INVALID_ARGUMENT" } });
    const readOnly = await token(fake, ANN, [GMAIL_READONLY]);
    expect((await send(fake, readOnly, alternative({ to: BOB, subject: "s", text: "t", html: "h" }))).status).toBe(403);
    const sendOnly = await token(fake, ANN, [GMAIL_SEND]);
    expect((await send(fake, sendOnly, alternative({ to: BOB, subject: "s", text: "t", html: "h" }))).status).toBe(200);
    expect((await fake.fetch(`${BASE}/messages/send`, { method: "POST", body: "{}" })).status).toBe(401);
  });

  it("is strict about what it doesn't model", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const extra = await send(fake, t, alternative({ to: BOB, subject: "s", text: "t", html: "h" }), { labelIds: ["X"] });
    expect(extra.status).toBe(501);
    expect(await extra.json()).toMatchObject({ error: "fake_unimplemented", kind: "body_field", field: "labelIds" });
    expect((await fake.fetch(`${BASE}/messages/send?uploadType=media`, auth(t, { method: "POST", body: "{}" }))).status).toBe(501);
    expect((await fake.fetch(`${BASE}/drafts`, auth(t))).status).toBe(501);
  });
});
