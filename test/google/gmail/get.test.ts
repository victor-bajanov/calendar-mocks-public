import { describe, expect, it } from "vitest";
import { ANN, BASE, BOB, GMAIL_METADATA, GMAIL_READONLY, ICS, alternative, auth, getMessage, listIds, sendOk, setup, token, unb64url } from "./helpers.ts";

describe("users.messages.get", () => {
  it("format=raw returns the stored RFC 822 as base64url, with the Message-ID and Date Gmail adds", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const source = alternative({ from: ANN, to: BOB, subject: "raw", text: "t", html: "h" });
    const { id, threadId } = await sendOk(fake, t, source);
    const msg = await getMessage(fake, t, id, "raw");
    expect(msg.payload).toBeUndefined();
    expect(msg).toMatchObject({ id, threadId, labelIds: ["SENT"] });
    const raw = unb64url(msg.raw);
    expect(raw.endsWith(source)).toBe(true);
    expect(raw).toMatch(/^Date: .+\r\nMessage-ID: <.+>\r\n/);
  });

  it("format=metadata returns only headers, filtered by metadataHeaders", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const { id } = await sendOk(fake, t, alternative({ from: ANN, to: BOB, subject: "meta", text: "t", html: "h" }));
    const res = await fake.fetch(`${BASE}/messages/${id}?format=metadata&metadataHeaders=Subject&metadataHeaders=to`, auth(t));
    const msg = (await res.json()) as Record<string, any>;
    expect(msg.payload.headers).toEqual([
      { name: "To", value: BOB },
      { name: "Subject", value: "meta" },
    ]);
    expect(msg.payload.parts).toBeUndefined();
    const minimal = await getMessage(fake, t, id, "minimal");
    expect(minimal.payload).toBeUndefined();
    expect(minimal.snippet).toBe("t");
  });

  it("defaults to format=full, and the metadata scope can't read full or raw", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const { id } = await sendOk(fake, t, alternative({ to: BOB, subject: "d", text: "t", html: "h" }));
    const full = (await (await fake.fetch(`${BASE}/messages/${id}`, auth(t))).json()) as Record<string, any>;
    expect(full.payload.mimeType).toBe("multipart/alternative");
    const meta = await token(fake, ANN, [GMAIL_METADATA]);
    const refused = await fake.fetch(`${BASE}/messages/${id}?format=full`, auth(meta));
    expect(refused.status).toBe(403);
    expect(await refused.json()).toMatchObject({ error: { message: "Metadata scope doesn't allow format FULL" } });
    expect((await fake.fetch(`${BASE}/messages/${id}?format=metadata`, auth(meta))).status).toBe(200);
  });

  it("answers 404 for another mailbox's message, 400 for a malformed id or format", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    const { id } = await sendOk(fake, t, alternative({ to: "x@example.test", subject: "d", text: "t", html: "h" }));
    const bob = await token(fake, BOB, [GMAIL_READONLY]);
    const missing = await fake.fetch(`${BASE}/messages/${id}`, auth(bob));
    expect(missing.status).toBe(404);
    expect(await missing.json()).toEqual({
      error: {
        code: 404,
        message: "Requested entity was not found.",
        errors: [{ message: "Requested entity was not found.", domain: "global", reason: "notFound" }],
        status: "NOT_FOUND",
      },
    });
    expect((await fake.fetch(`${BASE}/messages/not-an-id`, auth(t))).status).toBe(400);
    expect((await fake.fetch(`${BASE}/messages/${id}?format=weird`, auth(t))).status).toBe(400);
    expect((await fake.fetch(`${BASE}/messages/${id}/attachments/nope`, auth(t))).status).toBe(400);
  });

  it("renders seeded mail (no raw source) as a full MIME payload with attachments", async () => {
    const { fake } = await setup({
      gmail: {
        messages: [
          {
            account: BOB,
            labelIds: ["INBOX", "UNREAD"],
            from: { name: "Ann Example", address: ANN },
            to: [BOB],
            subject: "Seeded é",
            text: "seeded text",
            html: "<p>seeded</p>",
            attachments: [{ filename: "invite.ics", contentType: "text/calendar", contentBase64: Buffer.from(ICS).toString("base64") }],
          },
        ],
      },
    });
    const bob = await token(fake, BOB, [GMAIL_READONLY]);
    const [id] = await listIds(fake, bob, "in:inbox is:unread from:ann");
    const msg = await getMessage(fake, bob, id!);
    expect(msg.labelIds).toEqual(["UNREAD", "INBOX"]);
    const h = Object.fromEntries((msg.payload.headers as { name: string; value: string }[]).map((x) => [x.name, x.value]));
    expect(h.Subject).toBe("Seeded é");
    expect(h.From).toBe("Ann Example <ann@example.test>");
    expect(msg.payload.mimeType).toBe("multipart/mixed");
    const [alt, att] = msg.payload.parts;
    expect(unb64url(alt.parts[0].body.data)).toBe("seeded text");
    const res = await fake.fetch(`${BASE}/messages/${id}/attachments/${att.body.attachmentId}`, auth(bob));
    expect(unb64url(((await res.json()) as { data: string }).data)).toBe(ICS);
  });
});
