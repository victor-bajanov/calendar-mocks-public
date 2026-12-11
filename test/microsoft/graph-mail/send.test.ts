import { describe, expect, it } from "vitest";
import { defineModule, INBOX, mailboxes, type Mailboxes } from "../../../src/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphMail } from "../../../src/microsoft/graph-mail/index.ts";
import { ALICE, BOB, CAROL, DAVE, graph, graphErrorBody, mailFake, message, send, tokenFor } from "./helpers.ts";

const ICS = Buffer.from("BEGIN:VCALENDAR\r\nVERSION:2.0\r\nEND:VCALENDAR\r\n").toString("base64");

describe("POST /me/sendMail", () => {
  it("answers 202 with no body, files the sender's copy in Sent Items and delivers to a recipient's Inbox", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const bob = await tokenFor(fake, BOB);
    const res = await send(fake, alice, message(BOB, { subject: "Report ready" }));
    expect(res.status).toBe(202);
    expect(res.text).toBe("");

    const sent = await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice });
    expect(sent.status).toBe(200);
    expect(sent.body.value).toHaveLength(1);
    const m = sent.body.value[0];
    expect(m).toMatchObject({
      "@odata.etag": expect.stringMatching(/^W\/".+"$/),
      id: expect.stringMatching(/^AAMk[A-Za-z0-9_-]+$/),
      subject: "Report ready",
      sentDateTime: "2026-01-06T10:00:00Z",
      receivedDateTime: "2026-01-06T10:00:00Z",
      hasAttachments: false,
      internetMessageId: expect.stringMatching(/^<.+@.+\.test>$/),
      isRead: true,
      isDraft: false,
      body: { contentType: "html", content: '<p>Hi <a href="https://example.com/x?t=1">there</a></p>' },
      bodyPreview: "Hi there",
      from: { emailAddress: { name: "Alice Example", address: ALICE } },
      sender: { emailAddress: { name: "Alice Example", address: ALICE } },
      toRecipients: [{ emailAddress: { name: BOB, address: BOB } }],
      ccRecipients: [],
      bccRecipients: [],
      replyTo: [],
    });

    const inbox = await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: bob });
    expect(inbox.body.value).toHaveLength(1);
    expect(inbox.body.value[0]).toMatchObject({ subject: "Report ready", isRead: false, internetMessageId: m.internetMessageId });
    expect(inbox.body.value[0].id).not.toBe(m.id);
  });

  it("keeps a text body as text", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB, { body: { contentType: "Text", content: "line 1\nline 2" } }));
    const sent = await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice });
    expect(sent.body.value[0].body).toEqual({ contentType: "text", content: "line 1\nline 2" });
    expect(sent.body.value[0].bodyPreview).toBe("line 1 line 2");
  });

  it("hides bcc recipients from the delivered copies", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB, { ccRecipients: [{ emailAddress: { address: CAROL, name: "Carol" } }], bccRecipients: [{ emailAddress: { address: DAVE } }] }));
    const sent = await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice });
    expect(sent.body.value[0].ccRecipients).toEqual([{ emailAddress: { name: "Carol", address: CAROL } }]);
    expect(sent.body.value[0].bccRecipients).toEqual([{ emailAddress: { name: DAVE, address: DAVE } }]);
    const dave = await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: await tokenFor(fake, DAVE) });
    expect(dave.body.value).toHaveLength(1);
    expect(dave.body.value[0].bccRecipients).toEqual([]);
  });

  it("stores file attachments, including a text/calendar one, readable by id", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const res = await send(
      fake,
      alice,
      message(BOB, {
        attachments: [{ "@odata.type": "#microsoft.graph.fileAttachment", name: "invite.ics", contentType: "text/calendar; method=REQUEST", contentBytes: ICS }],
      }),
    );
    expect(res.status).toBe(202);
    const sent = await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice, query: { $select: "id,hasAttachments" } });
    const id = sent.body.value[0].id;
    expect(sent.body.value[0].hasAttachments).toBe(true);

    const list = await graph(fake, "GET", `/me/messages/${id}/attachments`, { token: alice });
    expect(list.status).toBe(200);
    expect(list.body.value).toEqual([
      {
        "@odata.type": "#microsoft.graph.fileAttachment",
        "@odata.mediaContentType": "text/calendar; method=REQUEST",
        id: expect.stringMatching(/^AAMk[A-Za-z0-9_-]+$/),
        lastModifiedDateTime: "2026-01-06T10:00:00Z",
        name: "invite.ics",
        contentType: "text/calendar; method=REQUEST",
        size: Buffer.from(ICS, "base64").length,
        isInline: false,
        contentId: null,
        contentLocation: null,
        contentBytes: ICS,
      },
    ]);
    const one = await graph(fake, "GET", `/me/messages/${id}/attachments/${list.body.value[0].id}`, { token: alice });
    expect(one.body).toMatchObject({ name: "invite.ics", contentBytes: ICS });
    const missing = await graph(fake, "GET", `/me/messages/${id}/attachments/AAMkNOPE`, { token: alice });
    expect(missing.status).toBe(404);
    expect(missing.body).toEqual(graphErrorBody("ErrorItemNotFound"));
  });

  it("files nothing in Sent Items with saveToSentItems false, and still delivers", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    expect((await send(fake, alice, message(BOB), { saveToSentItems: false })).status).toBe(202);
    expect((await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice })).body.value).toEqual([]);
    expect((await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: await tokenFor(fake, BOB) })).body.value).toHaveLength(1);
  });

  it("treats from = the sender's own address as an ordinary send", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    expect((await send(fake, alice, message(BOB, { from: { emailAddress: { address: "ALICE@contoso.test" } } }))).status).toBe(202);
  });

  it("refuses from = another mailbox without a grant: 403 ErrorSendAsDenied, nothing stored", async () => {
    const fake = await mailFake();
    const dave = await tokenFor(fake, DAVE);
    const res = await send(fake, dave, message(BOB, { from: { emailAddress: { address: ALICE } } }));
    expect(res.status).toBe(403);
    expect(res.body).toEqual(graphErrorBody("ErrorSendAsDenied", /does not have the right to send mail on behalf of the specified sending account/));
    expect((await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: dave })).body.value).toEqual([]);
    expect((await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: await tokenFor(fake, BOB) })).body.value).toEqual([]);
  });

  it("sends as another mailbox with a Send As grant: from and sender are the mailbox, the copy in the delegate's Sent Items", async () => {
    const fake = await mailFake({ graphMail: { permissions: [{ mailbox: ALICE, delegate: DAVE, sendAs: true }] } });
    const dave = await tokenFor(fake, DAVE);
    expect((await send(fake, dave, message(BOB, { from: { emailAddress: { address: ALICE } } }))).status).toBe(202);
    const sent = (await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: dave })).body.value;
    expect(sent).toHaveLength(1);
    expect(sent[0].from).toEqual({ emailAddress: { name: "Alice Example", address: ALICE } });
    expect(sent[0].sender).toEqual({ emailAddress: { name: "Alice Example", address: ALICE } });
    const inbox = (await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: await tokenFor(fake, BOB) })).body.value;
    expect(inbox[0].from.emailAddress.address).toBe(ALICE);
    expect(inbox[0].sender.emailAddress.address).toBe(ALICE);
  });

  it("sends on behalf with a Send on Behalf grant: from is the mailbox, sender the delegate", async () => {
    const fake = await mailFake({ graphMail: { permissions: [{ mailbox: ALICE, delegate: DAVE, sendOnBehalf: true }] } });
    const dave = await tokenFor(fake, DAVE);
    expect((await send(fake, dave, message(BOB, { from: { emailAddress: { address: ALICE } } }))).status).toBe(202);
    const inbox = (await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: await tokenFor(fake, BOB) })).body.value;
    expect(inbox[0].from).toEqual({ emailAddress: { name: "Alice Example", address: ALICE } });
    expect(inbox[0].sender).toEqual({ emailAddress: { name: "Dave Example", address: DAVE } });
  });

  it("needs Mail.Send (403 ErrorAccessDenied) and a token (401)", async () => {
    const fake = await mailFake();
    const readOnly = await tokenFor(fake, ALICE, ["Mail.Read"]);
    const res = await send(fake, readOnly, message(BOB));
    expect(res.status).toBe(403);
    expect(res.body).toEqual(graphErrorBody("ErrorAccessDenied"));
    const anon = await graph(fake, "POST", "/me/sendMail", { body: { message: message(BOB) } });
    expect(anon.status).toBe(401);
    expect(anon.body.error.code).toBe("InvalidAuthenticationToken");
  });

  it("refuses a message with no recipients or a malformed address: 400 ErrorInvalidRecipients", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    for (const msg of [message([]), message("not-an-address")]) {
      const res = await send(fake, alice, msg);
      expect(res.status).toBe(400);
      expect(res.body).toEqual(graphErrorBody("ErrorInvalidRecipients"));
    }
  });

  it("refuses a missing message or a malformed body: 400", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const none = await graph(fake, "POST", "/me/sendMail", { token: alice, body: { saveToSentItems: true } });
    expect(none.status).toBe(400);
    expect(none.body.error.code).toBe("ErrorInvalidRequest");
    const bad = await graph(fake, "POST", "/me/sendMail", { token: alice, rawBody: "{", headers: { "content-type": "application/json" } });
    expect(bad.status).toBe(400);
    expect(bad.body.error.code).toBe("BadRequest");
    const b64 = await send(fake, alice, message(BOB, { attachments: [{ "@odata.type": "#microsoft.graph.fileAttachment", name: "a", contentType: "text/plain", contentBytes: "!!" }] }));
    expect(b64.status).toBe(400);
    expect(b64.body.error.code).toBe("ErrorInvalidRequest");
  });

  it("is a 501 for what it doesn't model: an unknown message field, a non-file attachment, a MIME body", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const field = await send(fake, alice, message(BOB, { importance: "high" }));
    expect(field.status).toBe(501);
    expect(field.body).toMatchObject({ error: "fake_unimplemented", kind: "body_field", field: "importance" });
    const item = await send(fake, alice, message(BOB, { attachments: [{ "@odata.type": "#microsoft.graph.itemAttachment", name: "x" }] }));
    expect(item.status).toBe(501);
    const mime = await graph(fake, "POST", "/me/sendMail", { token: alice, rawBody: "U3ViamVjdDogeA==", headers: { "content-type": "text/plain" } });
    expect(mime.status).toBe(501);
    const top = await graph(fake, "POST", "/me/sendMail", { token: alice, body: { message: message(BOB), extra: 1 } });
    expect(top.status).toBe(501);
  });

  it("serves /users/{upn or id}/sendMail for the signed-in user", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const oid = fake.store.directory.findAccount("microsoft", ALICE)!.subject;
    expect((await send(fake, alice, message(BOB), {}, `/users/${ALICE}/sendMail`)).status).toBe(202);
    expect((await send(fake, alice, message(BOB), {}, `/users/${oid}/sendMail`)).status).toBe(202);
    expect((await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice })).body.value).toHaveLength(2);
  });

  it("refuses /users/{other}/sendMail: 404 ErrorItemNotFound without Send As, 404 ErrorInvalidUser for an unknown user", async () => {
    const fake = await mailFake({ graphMail: { permissions: [{ mailbox: ALICE, delegate: DAVE, sendOnBehalf: true }] } });
    const dave = await tokenFor(fake, DAVE);
    const other = await send(fake, dave, message(BOB), {}, `/users/${ALICE}/sendMail`);
    expect(other.status).toBe(404);
    expect(other.body).toEqual(graphErrorBody("ErrorItemNotFound"));
    const unknown = await send(fake, dave, message(BOB), {}, `/users/nobody@contoso.test/sendMail`);
    expect(unknown.status).toBe(404);
    expect(unknown.body).toEqual(graphErrorBody("ErrorInvalidUser", "The requested user 'nobody@contoso.test' is invalid."));
  });

  it("sends from another mailbox through /users/{mailbox}/sendMail with Send As and Mail.Send.Shared, filed in that mailbox", async () => {
    const fake = await mailFake({ graphMail: { permissions: [{ mailbox: ALICE, delegate: DAVE, sendAs: true }] } });
    const plain = await tokenFor(fake, DAVE);
    const denied = await send(fake, plain, message(BOB), {}, `/users/${ALICE}/sendMail`);
    expect(denied.status).toBe(403);
    expect(denied.body.error.code).toBe("ErrorAccessDenied");
    const shared = await tokenFor(fake, DAVE, ["Mail.Send.Shared"]);
    expect((await send(fake, shared, message(BOB), {}, `/users/${ALICE}/sendMail`)).status).toBe(202);
    const sent = (await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: await tokenFor(fake, ALICE) })).body.value;
    expect(sent).toHaveLength(1);
    expect(sent[0].from.emailAddress.address).toBe(ALICE);
  });

  it("puts the message in the shared mailbox store, so another provider's recipient gets it", async () => {
    let store: Mailboxes | undefined;
    const probe = defineModule({ name: "probe", setup: (ctx) => void (store = mailboxes(ctx)) });
    const fake = await mailFake({}, { modules: [entra, graphMail, probe] });
    const gina = fake.store.directory.addAccount({ provider: "google", address: "gina@example.test" });
    await send(fake, await tokenFor(fake, ALICE), message("gina@example.test", { subject: "Cross" }));
    expect(store!.search(gina, { folder: INBOX }).map((m) => m.subject)).toEqual(["Cross"]);
  });
});
