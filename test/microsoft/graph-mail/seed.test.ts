import { describe, expect, it } from "vitest";
import { ALICE, BOB, control, DAVE, graph, mailFake, tokenFor } from "./helpers.ts";

describe("graphMail seed section", () => {
  it("files seeded messages in a mailbox's folders, Graph-shaped, with no delivery", async () => {
    const fake = await mailFake({
      graphMail: {
        messages: [
          {
            mailbox: ALICE,
            folder: "inbox",
            isRead: true,
            message: {
              subject: "Share invite",
              from: { emailAddress: { address: DAVE, name: "Dave" } },
              toRecipients: [{ emailAddress: { address: ALICE } }],
              body: { contentType: "Text", content: "please accept" },
            },
          },
          { mailbox: ALICE, folder: "sentitems", message: { subject: "Old", toRecipients: [{ emailAddress: { address: BOB } }] } },
        ],
      },
    });
    const alice = await tokenFor(fake, ALICE);
    const inbox = (await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: alice })).body.value;
    expect(inbox).toHaveLength(1);
    expect(inbox[0]).toMatchObject({ subject: "Share invite", isRead: true, from: { emailAddress: { address: DAVE, name: "Dave" } } });
    const sent = (await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: alice })).body.value;
    expect(sent[0]).toMatchObject({ subject: "Old", from: { emailAddress: { address: ALICE } } });
    expect((await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: await tokenFor(fake, BOB) })).body.value).toEqual([]);
  });

  it("rejects the whole seed for a bad entry", async () => {
    const fake = await mailFake();
    for (const graphMail of [
      { messages: [{ mailbox: "nobody@contoso.test", folder: "inbox", message: { subject: "x" } }] },
      { messages: [{ mailbox: ALICE, folder: "drafts", message: { subject: "x" } }] },
      { permissions: [{ mailbox: ALICE, delegate: "nobody@contoso.test", sendAs: true }] },
      { permissions: [{ mailbox: ALICE, delegate: DAVE, sendAs: "yes" }] },
      { other: [] },
    ]) {
      const res = await control(fake, "POST", "/seed", { graphMail });
      expect(res.status, JSON.stringify(graphMail)).toBeGreaterThanOrEqual(400);
    }
    const alice = await tokenFor(fake, ALICE);
    expect((await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: alice })).body.value).toEqual([]);
  });

  it("survives a snapshot round trip", async () => {
    const fake = await mailFake({ graphMail: { permissions: [{ mailbox: ALICE, delegate: DAVE, sendAs: true }] } });
    const snap = await fake.handle(new Request("http://127.0.0.1/__fake/snapshot"), { allowControl: true });
    const body = await snap.text();
    await control(fake, "POST", "/reset", {});
    const put = await fake.handle(
      new Request("http://127.0.0.1/__fake/snapshot", { method: "PUT", headers: { "content-type": "application/json" }, body }),
      { allowControl: true },
    );
    expect(put.status).toBe(200);
    const dave = await tokenFor(fake, DAVE);
    const res = await graph(fake, "POST", "/me/sendMail", {
      token: dave,
      body: { message: { subject: "x", toRecipients: [{ emailAddress: { address: BOB } }], from: { emailAddress: { address: ALICE } } } },
    });
    expect(res.status).toBe(202);
  });
});
