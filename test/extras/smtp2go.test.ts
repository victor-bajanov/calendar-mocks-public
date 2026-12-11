import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { createFake, defineModule, INBOX, mailboxes, type Fake, type Mailboxes } from "../../src/index.ts";
import { smtp2go } from "../../src/extras/smtp2go/index.ts";

const SEND = "https://api.smtp2go.com/v3/email/send";
const START = Date.UTC(2026, 0, 6, 10);
const KEY = "api-00000000000000000000000000000000";

async function control(fake: Fake, method: string, path: string, body?: unknown): Promise<Response> {
  return fake.handle(
    new Request(`http://127.0.0.1${path}`, {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );
}

async function setup(): Promise<{ fake: Fake; mail: Mailboxes }> {
  let mail: Mailboxes | undefined;
  const probe = defineModule({ name: "probe", setup: (ctx) => void (mail = mailboxes(ctx)) });
  const fake = createFake({ seed: "s1", clock: { realNow: () => START, startAt: START }, modules: [smtp2go, probe] });
  const res = await control(fake, "POST", "/__fake/seed", {
    accounts: [
      { provider: "google", address: "g@example.test" },
      { provider: "microsoft", address: "m@example.test" },
    ],
    smtp2go: { apiKeys: [KEY] },
  });
  expect(res.status, await res.clone().text()).toBe(200);
  return { fake, mail: mail! };
}

function send(fake: Fake, body: Record<string, unknown>, headers: Record<string, string> = { "X-Smtp2go-Api-Key": KEY }): Promise<Response> {
  return fake.fetch(SEND, { method: "POST", headers: { "content-type": "application/json", ...headers }, body: JSON.stringify(body) });
}

const acct = (fake: Fake, provider: string, address: string) => fake.store.directory.findAccount(provider, address)!;

describe("SMTP2GO email/send", () => {
  it("accepts a send and delivers it to the Inbox of every recipient that is a fake account, on either provider", async () => {
    const { fake, mail } = await setup();
    const res = await send(fake, {
      sender: "System <noreply@sender.example.test>",
      to: ["g@example.test", "Em <M@example.test>", "outsider@example.org"],
      subject: "Your account",
      text_body: "hello",
      html_body: "<p>hello</p>",
      custom_headers: [{ header: "X-Thing", value: "1" }],
      attachments: [{ filename: "a.txt", fileblob: "aGk=", mimetype: "text/plain" }],
    });
    expect(res.status).toBe(200);
    const body = (await res.json()) as { request_id: string; data: Record<string, unknown> };
    expect(body.request_id).toMatch(/^[0-9a-f-]{36}$/);
    expect(body.data).toMatchObject({ succeeded: 3, failed: 0, failures: [] });
    expect(body.data.email_id).toEqual(expect.any(String));

    for (const [provider, address] of [
      ["google", "g@example.test"],
      ["microsoft", "m@example.test"],
    ] as const) {
      const [m, ...rest] = mail.search(acct(fake, provider, address), { folder: INBOX });
      expect(rest).toEqual([]);
      expect(m).toMatchObject({
        folders: [INBOX],
        from: { name: "System", address: "noreply@sender.example.test" },
        to: [
          { name: null, address: "g@example.test" },
          { name: "Em", address: "m@example.test" },
          { name: null, address: "outsider@example.org" },
        ],
        bcc: [],
        subject: "Your account",
        text: "hello",
        html: "<p>hello</p>",
        headers: [{ name: "X-Thing", value: "1" }],
        attachments: [{ filename: "a.txt", contentType: "text/plain", size: 2, contentBase64: "aGk=" }],
        read: false,
      });
    }
    // A third-party sender: nothing lands in anyone's Sent folder.
    expect(mail.all().filter((m) => m.folders.includes("sent"))).toEqual([]);
  });

  it("delivers to bcc recipients without showing them the bcc list", async () => {
    const { fake, mail } = await setup();
    await send(fake, { sender: "noreply@sender.example.test", to: ["outsider@example.org"], bcc: ["m@example.test"], subject: "s", text_body: "t" });
    const [m] = mail.search(acct(fake, "microsoft", "m@example.test"), { folder: INBOX });
    expect(m).toMatchObject({ subject: "s", bcc: [] });
  });

  it("takes the API key from the body as well", async () => {
    const { fake } = await setup();
    const res = await send(fake, { api_key: KEY, sender: "a@sender.example.test", to: ["g@example.test"], subject: "s", text_body: "t" }, {});
    expect(res.status).toBe(200);
  });

  it("refuses a missing or unknown API key with 401", async () => {
    const { fake, mail } = await setup();
    for (const headers of [{}, { "X-Smtp2go-Api-Key": "api-wrong" }]) {
      const res = await send(fake, { sender: "a@sender.example.test", to: ["g@example.test"], subject: "s", text_body: "t" }, headers);
      expect(res.status).toBe(401);
      expect(await res.json()).toMatchObject({ request_id: expect.any(String), data: { error_code: "E_ApiResponseCodes.API_KEY_INVALID", error: expect.any(String) } });
    }
    expect(mail.all()).toEqual([]);
  });

  it("refuses a payload without sender, recipients or body with 400 and the failing fields", async () => {
    const { fake } = await setup();
    const res = await send(fake, { subject: "s" });
    expect(res.status).toBe(400);
    const body = (await res.json()) as { data: { error_code: string; field_validation_errors: Record<string, unknown> } };
    expect(body.data.error_code).toBe("E_ApiResponseCodes.NON_VALIDATING_IN_PAYLOAD");
    expect(Object.keys(body.data.field_validation_errors).sort()).toEqual(["body", "sender", "to"]);
  });

  it("refuses an attachment whose fileblob isn't base64, delivering nothing", async () => {
    const { fake, mail } = await setup();
    const res = await send(fake, { sender: "a@sender.example.test", to: ["g@example.test"], text_body: "t", attachments: [{ filename: "a", fileblob: "not base64!" }] });
    expect(res.status).toBe(400);
    expect(mail.all()).toEqual([]);
  });

  it("refuses a forbidden custom header", async () => {
    const { fake } = await setup();
    const res = await send(fake, { sender: "a@sender.example.test", to: ["g@example.test"], text_body: "t", custom_headers: [{ header: "Content-Type", value: "x" }] });
    expect(res.status).toBe(400);
  });

  it("counts a malformed recipient address as failed and still delivers the rest", async () => {
    const { fake, mail } = await setup();
    const res = await send(fake, { sender: "a@sender.example.test", to: ["g@example.test", "not-an-address"], subject: "s", text_body: "t" });
    expect(res.status).toBe(200);
    expect(((await res.json()) as { data: unknown }).data).toMatchObject({ succeeded: 1, failed: 1, failures: ["not-an-address"] });
    expect(mail.search(acct(fake, "google", "g@example.test"))).toHaveLength(1);
  });

  it("refuses unmodelled fields loudly", async () => {
    const { fake } = await setup();
    const res = await send(fake, { sender: "a@sender.example.test", to: ["g@example.test"], text_body: "t", template_id: "x" });
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ error: "fake_unimplemented", field: "template_id" });
  });

  it("keeps an outbox journal of every accepted send", async () => {
    const { fake } = await setup();
    const res = await send(fake, { sender: "a@sender.example.test", to: ["g@example.test", "outsider@example.org"], subject: "s", text_body: "t" });
    const { data } = (await res.json()) as { data: { email_id: string } };
    const outbox = await control(fake, "GET", "/__fake/outbox?source=smtp2go");
    const { outboxes } = (await outbox.json()) as { outboxes: { smtp2go: unknown[] } };
    expect(outboxes.smtp2go).toEqual([
      expect.objectContaining({
        emailId: data.email_id,
        atMs: START,
        sender: { name: null, address: "a@sender.example.test" },
        to: ["g@example.test", "outsider@example.org"],
        cc: [],
        bcc: [],
        subject: "s",
        text: "t",
        html: null,
        delivered: ["g@example.test"],
        failures: [],
      }),
    ]);
  });

  it("is exported from the package entry point", () => {
    expect(pkg.smtp2go).toBe(smtp2go);
  });
});
