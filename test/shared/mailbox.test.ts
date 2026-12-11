import { describe, expect, it } from "vitest";
import { ALPHABETS, accountRef, createFake, defineModule, mailboxes, type Fake, type Mailboxes } from "../../src/index.ts";

function world(): { fake: Fake; mail: Mailboxes; mail2: Mailboxes } {
  const got: Mailboxes[] = [];
  const g = defineModule({
    name: "gmail",
    setup(ctx) {
      const m = mailboxes(ctx);
      m.configureProvider("google", {
        id: (ids, kind) => (kind === "messageId" ? `<${ids.token("gmail.mid", { length: 12 })}@mail.example.test>` : ids.token(`gmail.${kind}`, { length: 16, alphabet: ALPHABETS.hex })),
        selfDelivery: "label",
      });
      got.push(m);
    },
  });
  const ms = defineModule({
    name: "graphmail",
    setup(ctx) {
      const m = mailboxes(ctx);
      m.configureProvider("microsoft", { id: (ids, kind) => ids.token(`graph.${kind}`, { length: 20, prefix: "AAMk", alphabet: ALPHABETS.base64url }) });
      got.push(m);
    },
  });
  // A fixed real-time source: the virtual clock moves only when a test advances it.
  const fake = createFake({ seed: "s", clock: { realNow: () => Date.UTC(2030, 0, 1), startAt: "2026-01-06T10:00:00Z" }, modules: [g, ms] });
  const d = fake.store.directory;
  d.addAccount({ provider: "google", address: "a@example.test", displayName: "Ann", aliases: ["ann@example.test"] });
  d.addAccount({ provider: "google", address: "b@example.test" });
  d.addAccount({ provider: "microsoft", address: "m@example.test" });
  return { fake, mail: got[0]!, mail2: got[1]! };
}

const acct = (fake: Fake, provider: string, address: string) => fake.store.directory.findAccount(provider, address)!;

describe("mailboxes", () => {
  it("is one store shared by every module of the fake", () => {
    const { mail, mail2 } = world();
    expect(mail).toBe(mail2);
  });

  it("stores the sender's copy in Sent and delivers to every recipient that is a fake account, across providers", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const { sent, delivered } = mail.send({
      owner: a,
      to: ["b@example.test", { name: "Em", address: "M@example.test" }, "outsider@example.org"],
      cc: [],
      bcc: ["b@example.test"],
      subject: "Hello",
      text: "body",
      headers: [{ name: "X-Thing", value: "1" }],
    });
    expect(sent).toMatchObject({
      owner: accountRef(a),
      folders: ["sent"],
      from: { name: "Ann", address: "a@example.test" },
      to: [
        { name: null, address: "b@example.test" },
        { name: "Em", address: "m@example.test" },
        { name: null, address: "outsider@example.org" },
      ],
      bcc: [{ name: null, address: "b@example.test" }],
      subject: "Hello",
      sentAtMs: Date.parse("2026-01-06T10:00:00Z"),
      headers: [{ name: "X-Thing", value: "1" }],
    });
    expect(sent.id).toMatch(/^[0-9a-f]{16}$/);
    expect(sent.messageId).toMatch(/^<.+@mail\.example\.test>$/);
    // One copy per recipient account, bcc hidden from recipients, provider id formats.
    expect(delivered.map((m) => [m.owner, m.folders, m.bcc])).toEqual([
      [accountRef(acct(fake, "google", "b@example.test")), ["inbox"], []],
      [accountRef(acct(fake, "microsoft", "m@example.test")), ["inbox"], []],
    ]);
    expect(delivered[1]!.id).toMatch(/^AAMk/);
    expect(new Set([sent.messageId, ...delivered.map((m) => m.messageId)]).size).toBe(1);
    expect(delivered.every((m) => m.read === false)).toBe(true);
    expect(sent.read).toBe(true);
  });

  it("delivers a self-addressed message as one message in Sent and Inbox, or as two copies, by provider", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const self = mail.send({ owner: a, to: ["ann@example.test"], subject: "Note to self" });
    expect(self.sent.folders).toEqual(["sent", "inbox"]);
    expect(self.delivered).toEqual([]);
    const m = acct(fake, "microsoft", "m@example.test");
    const msSelf = mail.send({ owner: m, to: ["m@example.test"], subject: "Note to self" });
    expect(msSelf.sent.folders).toEqual(["sent"]);
    expect(msSelf.delivered.map((x) => x.folders)).toEqual([["inbox"]]);
  });

  it("sends from an explicit From (a send-as alias) while filing under the owner", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const { sent } = mail.send({ owner: a, from: { name: "Exec", address: "exec@example.test" }, to: ["b@example.test"], subject: "s" });
    expect(sent.owner).toBe(accountRef(a));
    expect(sent.from).toEqual({ name: "Exec", address: "exec@example.test" });
  });

  it("keeps attachments, retrievable per copy", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const b = acct(fake, "google", "b@example.test");
    const ics = btoa("BEGIN:VCALENDAR\r\nEND:VCALENDAR\r\n");
    const { sent, delivered } = mail.send({
      owner: a,
      to: ["b@example.test"],
      subject: "Invite",
      attachments: [{ filename: "invite.ics", contentType: "text/calendar", contentBase64: ics }],
    });
    expect(sent.attachments[0]).toMatchObject({ filename: "invite.ics", contentType: "text/calendar", size: 32, inline: false, contentId: null });
    const copy = delivered[0]!;
    expect(copy.attachments[0]!.id).not.toBe(sent.attachments[0]!.id);
    expect(mail.attachment(b, copy.id, copy.attachments[0]!.id)?.contentBase64).toBe(ics);
    expect(mail.attachment(a, copy.id, copy.attachments[0]!.id)).toBeUndefined();
    expect(() => mail.send({ owner: a, to: [], attachments: [{ filename: "x", contentType: "text/plain", contentBase64: "!!" }] })).toThrow(/base64/);
  });

  it("threads a reply onto the original in each mailbox", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const b = acct(fake, "google", "b@example.test");
    const first = mail.send({ owner: a, to: ["b@example.test"], subject: "Q" });
    const reply = mail.send({ owner: b, to: ["a@example.test"], subject: "Re: Q", inReplyTo: first.sent.messageId });
    expect(reply.sent.threadId).toBe(first.delivered[0]!.threadId);
    expect(reply.delivered[0]!.threadId).toBe(first.sent.threadId);
    const fresh = mail.send({ owner: a, to: ["b@example.test"], subject: "Other" });
    expect(fresh.sent.threadId).not.toBe(first.sent.threadId);
  });

  it("searches with the criteria both providers' query languages need", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const b = acct(fake, "google", "b@example.test");
    mail.send({ owner: a, to: ["b@example.test"], subject: "Weekly report ready", text: "accept link" });
    fake.clock.advance(3_600_000);
    const t1 = fake.clock.now();
    mail.send({ owner: a, to: ["outsider@example.org"], cc: ["b@example.test"], subject: "Booking confirmed", attachments: [{ filename: "x.ics", contentType: "text/calendar", contentBase64: "" }] });
    fake.clock.advance(3_600_000);
    mail.send({ owner: b, to: ["a@example.test"], subject: "weekly REPORT thoughts" });

    const subjects = (q: Parameters<Mailboxes["search"]>[1], who = a) => mail.search(who, q).map((m) => m.subject);
    // Gmail in:sent, newest first.
    expect(subjects({ folder: "sent" })).toEqual(["Booking confirmed", "Weekly report ready"]);
    expect(subjects({ folder: "inbox" })).toEqual(["weekly REPORT thoughts"]);
    // to: covers to, cc and bcc, by substring or exact address; Graph's toRecipients is to only.
    expect(subjects({ folder: "sent", to: "b@example" })).toEqual(["Booking confirmed", "Weekly report ready"]);
    expect(subjects({ folder: "sent", to: { address: "B@example.test" }, recipientFields: ["to"] })).toEqual(["Weekly report ready"]);
    expect(subjects({ from: { address: "b@example.test" } })).toEqual(["weekly REPORT thoughts"]);
    // subject: case-insensitive contains, or exact.
    expect(subjects({ subject: "weekly report" })).toEqual(["weekly REPORT thoughts", "Weekly report ready"]);
    expect(subjects({ subject: { equals: "Weekly report ready" } })).toEqual(["Weekly report ready"]);
    // after:/before: on the sent time (or the received time, for Graph).
    expect(subjects({ after: t1 })).toEqual(["weekly REPORT thoughts", "Booking confirmed"]);
    expect(subjects({ before: t1 })).toEqual(["Weekly report ready"]);
    expect(subjects({ after: t1, dateField: "received" })).toEqual(["weekly REPORT thoughts", "Booking confirmed"]);
    expect(subjects({ hasAttachment: true })).toEqual(["Booking confirmed"]);
    expect(subjects({ text: "accept link" })).toEqual(["Weekly report ready"]);
    expect(subjects({ unread: true })).toEqual(["weekly REPORT thoughts"]);
    expect(subjects({ where: (m) => m.to.length === 1 && m.folders.includes("sent") })).toEqual(["Booking confirmed", "Weekly report ready"]);
    // Other mailboxes are not searched.
    expect(subjects({ folder: "sent" }, b)).toEqual(["weekly REPORT thoughts"]);
  });

  it("updates, files and removes messages within one mailbox only", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const b = acct(fake, "google", "b@example.test");
    const { delivered } = mail.send({ owner: a, to: ["b@example.test"], subject: "s" });
    const id = delivered[0]!.id;
    expect(() => mail.update(a, id, { read: true })).toThrow(/unknown message/);
    expect(mail.update(b, id, { read: true, labels: ["IMPORTANT"], folders: ["archive"] })).toMatchObject({ read: true, labels: ["IMPORTANT"], folders: ["archive"] });
    expect(mail.remove(a, id)).toBe(false);
    expect(mail.remove(b, id)).toBe(true);
    expect(mail.get(b, id)).toBeUndefined();
  });

  it("stores a message directly in a folder (an inbound one from outside, a draft)", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const m = mail.put({ owner: a, folders: ["inbox"], from: "outsider@example.org", to: ["a@example.test"], subject: "Hi" });
    expect(mail.search(a, { folder: "inbox" }).map((x) => x.id)).toEqual([m.id]);
  });

  it("keys mailboxes by provider and subject, so a renamed account keeps its mail and gets new mail", () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    const b = acct(fake, "google", "b@example.test");
    mail.send({ owner: a, to: ["b@example.test"], subject: "before" });
    fake.store.directory.renameAccount(b.key, "b2@example.test");
    mail.send({ owner: a, to: ["b2@example.test"], subject: "after" });
    expect(mail.search(b, { folder: "inbox" }).map((m) => m.subject)).toEqual(["after", "before"]);
    expect(mail.search(accountRef(b), { folder: "inbox" })).toHaveLength(2);
  });

  it("refuses an owner that isn't an account", () => {
    const { mail } = world();
    expect(() => mail.send({ owner: "google:nobody", to: [] })).toThrow(/unknown account/);
  });

  it("lists sent mail in the mail outbox, survives dump and load, and empties on reset", async () => {
    const { fake, mail } = world();
    const a = acct(fake, "google", "a@example.test");
    mail.send({ owner: a, to: ["b@example.test"], subject: "s" });
    const res = await fake.handle(new Request("http://127.0.0.1/__fake/outbox?source=mail"), { allowControl: true });
    const body = (await res.json()) as { outboxes: { mail: { subject: string; folders: string[] }[] } };
    expect(body.outboxes.mail.map((m) => [m.subject, m.folders])).toEqual([["s", ["sent"]]]);
    const dump = fake.store.dump();
    fake.reset();
    expect(mail.all()).toEqual([]);
    fake.store.load(dump);
    expect(mail.all()).toHaveLength(2);
  });
});
