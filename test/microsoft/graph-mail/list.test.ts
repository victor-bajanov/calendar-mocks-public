import { describe, expect, it } from "vitest";
import type { Fake } from "../../../src/index.ts";
import { ALICE, advance, BOB, CAROL, DAVE, graph, graphErrorBody, mailFake, message, send, sharedModules, tokenFor, V1 } from "./helpers.ts";

/** Alice sends `n` messages to Bob, one minute apart, subjects "m1".."mn". */
async function sendMany(fake: Fake, n: number, token: string): Promise<void> {
  for (let i = 1; i <= n; i++) {
    await send(fake, token, message(BOB, { subject: `m${i}` }));
    await advance(fake, 60_000);
  }
}

const SENT = "/me/mailFolders/sentitems/messages";

describe("GET mailFolders/{folder}/messages", () => {
  it("lists newest first, 10 a page by default, paging with @odata.nextLink ($skip)", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await sendMany(fake, 12, alice);
    const page1 = await graph(fake, "GET", SENT, { token: alice });
    expect(page1.status).toBe(200);
    expect(page1.body["@odata.context"]).toMatch(/^https:\/\/graph\.microsoft\.com\/v1\.0\/\$metadata#/);
    expect(page1.body.value.map((m: any) => m.subject)).toEqual(["m12", "m11", "m10", "m9", "m8", "m7", "m6", "m5", "m4", "m3"]);
    const next = page1.body["@odata.nextLink"];
    expect(next).toBe(`${V1}/me/mailFolders/sentitems/messages?%24skip=10`);
    const page2 = await graph(fake, "GET", next, { token: alice });
    expect(page2.body.value.map((m: any) => m.subject)).toEqual(["m2", "m1"]);
    expect(page2.body["@odata.nextLink"]).toBeUndefined();
  });

  it("keeps the query in the nextLink and builds it on the link base", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await sendMany(fake, 3, alice);
    const res = await graph(fake, "GET", SENT, {
      token: alice,
      query: { $top: "2", $select: "subject", $orderby: "sentDateTime desc", $filter: "sentDateTime ge 2026-01-01T00:00:00Z" },
      linkBase: "http://127.0.0.1:9555",
    });
    const next = new URL(res.body["@odata.nextLink"]);
    expect(next.origin + next.pathname).toBe("http://127.0.0.1:9555/graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages");
    expect(Object.fromEntries(next.searchParams)).toEqual({
      $top: "2",
      $select: "subject",
      $orderby: "sentDateTime desc",
      $filter: "sentDateTime ge 2026-01-01T00:00:00Z",
      $skip: "2",
    });
  });

  it("answers a client's typical Sent Items query: sentDateTime ge, ordered by sentDateTime desc, $select, $top", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await sendMany(fake, 3, alice); // 10:00, 10:01, 10:02
    const res = await graph(fake, "GET", SENT, {
      token: alice,
      query: {
        $filter: "sentDateTime ge 2026-01-06T10:01:00Z",
        $orderby: "sentDateTime desc",
        $select: "id,subject,sentDateTime,from,toRecipients,body,hasAttachments",
        $top: "50",
      },
    });
    expect(res.status).toBe(200);
    expect(res.body.value.map((m: any) => [m.subject, m.sentDateTime])).toEqual([
      ["m3", "2026-01-06T10:02:00Z"],
      ["m2", "2026-01-06T10:01:00Z"],
    ]);
    expect(Object.keys(res.body.value[0]).sort()).toEqual(
      ["@odata.etag", "body", "from", "hasAttachments", "id", "sentDateTime", "subject", "toRecipients"].sort(),
    );
    expect(res.body.value[0].body.content).toContain('href="https://example.com/x?t=1"');
  });

  it("answers the inbox query: receivedDateTime ge, ordered by receivedDateTime desc", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await sendMany(fake, 2, alice);
    const res = await graph(fake, "GET", "/me/mailFolders/inbox/messages", {
      token: await tokenFor(fake, BOB),
      query: { $filter: "receivedDateTime ge 2026-01-06T10:00:30Z", $orderby: "receivedDateTime desc", $select: "id,subject,from,toRecipients,body", $top: "50" },
    });
    expect(res.body.value.map((m: any) => m.subject)).toEqual(["m2"]);
  });

  it("refuses $orderby on a property the $filter doesn't lead with: 400 InefficientFilter", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const res = await graph(fake, "GET", SENT, {
      token: alice,
      query: { $filter: "contains(subject,'x') and sentDateTime ge 2026-01-01T00:00:00Z", $orderby: "sentDateTime desc" },
    });
    expect(res.status).toBe(400);
    expect(res.body).toEqual(graphErrorBody("InefficientFilter", "The restriction or sort order is too complex for this operation."));
  });

  it("filters by subject, sender, recipient, attachments and read state", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB, { subject: "Confirm: report" }));
    await send(fake, alice, message(CAROL, { subject: "It's other" }));
    await send(fake, alice, message(DAVE, { subject: "With file", attachments: [{ "@odata.type": "#microsoft.graph.fileAttachment", name: "a.txt", contentType: "text/plain", contentBytes: "aGk=" }] }));
    const subjects = async (filter: string) => {
      const res = await graph(fake, "GET", SENT, { token: alice, query: { $filter: filter } });
      expect(res.status, JSON.stringify(res.body)).toBe(200);
      return res.body.value.map((m: any) => m.subject).sort();
    };
    expect(await subjects("subject eq 'confirm: report'")).toEqual(["Confirm: report"]);
    expect(await subjects("subject eq 'It''s other'")).toEqual(["It's other"]);
    expect(await subjects("contains(subject,'REPORT')")).toEqual(["Confirm: report"]);
    expect(await subjects("startswith(subject,'with')")).toEqual(["With file"]);
    expect(await subjects(`toRecipients/any(r: r/emailAddress/address eq '${CAROL}')`)).toEqual(["It's other"]);
    expect(await subjects(`from/emailAddress/address eq '${ALICE}'`)).toHaveLength(3);
    expect(await subjects("hasAttachments eq true")).toEqual(["With file"]);
    expect(await subjects("isRead eq false")).toEqual([]);
    expect(await subjects("hasAttachments eq false and contains(subject,'o')")).toEqual(["Confirm: report", "It's other"]);
  });

  it("is a 501 for a $filter it doesn't model, and a 400 for a malformed literal", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    for (const filter of ["subject eq 'a' or subject eq 'b'", "importance eq 'high'", "not(isRead eq true)"]) {
      const res = await graph(fake, "GET", SENT, { token: alice, query: { $filter: filter } });
      expect(res.status, filter).toBe(501);
      expect(res.body.error).toBe("fake_unimplemented");
    }
    const bad = await graph(fake, "GET", SENT, { token: alice, query: { $filter: "sentDateTime ge yesterday" } });
    expect(bad.status).toBe(400);
    expect(bad.body.error.code).toBe("BadRequest");
  });

  it("refuses an unknown $select property (400) and a $top out of range (400)", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    const sel = await graph(fake, "GET", SENT, { token: alice, query: { $select: "id,nonsense" } });
    expect(sel.status).toBe(400);
    expect(sel.body).toEqual(graphErrorBody("RequestBroker--ParseUri", "Could not find a property named 'nonsense' on type 'microsoft.graph.message'."));
    for (const top of ["0", "1001", "x"]) {
      expect((await graph(fake, "GET", SENT, { token: alice, query: { $top: top } })).status, top).toBe(400);
    }
  });

  it("searches with $search, alone", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB, { subject: "Alpha" }));
    await send(fake, alice, message(BOB, { subject: "Beta", body: { contentType: "Text", content: "about alpha too" } }));
    await send(fake, alice, message(BOB, { subject: "Gamma", body: { contentType: "Text", content: "nothing" } }));
    const res = await graph(fake, "GET", SENT, { token: alice, query: { $search: '"alpha"' } });
    expect(res.body.value.map((m: any) => m.subject).sort()).toEqual(["Alpha", "Beta"]);
    const both = await graph(fake, "GET", SENT, { token: alice, query: { $search: '"alpha"', $filter: "isRead eq true" } });
    expect(both.status).toBe(400);
    const order = await graph(fake, "GET", SENT, { token: alice, query: { $search: '"alpha"', $orderby: "sentDateTime desc" } });
    expect(order.status).toBe(400);
  });

  it("needs Mail.Read: 403 ErrorAccessDenied", async () => {
    const fake = await mailFake();
    const res = await graph(fake, "GET", SENT, { token: await tokenFor(fake, ALICE, ["Mail.Send"]) });
    expect(res.status).toBe(403);
    expect(res.body).toEqual(graphErrorBody("ErrorAccessDenied"));
  });

  it("takes well-known folder names case-insensitively, and is a 501 for any other folder", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB));
    expect((await graph(fake, "GET", "/me/mailFolders/SentItems/messages", { token: alice })).body.value).toHaveLength(1);
    expect((await graph(fake, "GET", "/me/mailFolders/drafts/messages", { token: alice })).status).toBe(501);
  });

  it("takes Prefer IdType=\"ImmutableId\" (ids are immutable anyway) and is a 501 for other preferences", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB));
    const ok = await graph(fake, "GET", SENT, { token: alice, headers: { prefer: 'IdType="ImmutableId", outlook.timezone="UTC"' } });
    expect(ok.status).toBe(200);
    expect(ok.headers.get("preference-applied")).toBe('IdType="ImmutableId"');
    const text = await graph(fake, "GET", SENT, { token: alice, headers: { prefer: 'outlook.body-content-type="text"' } });
    expect(text.status).toBe(501);
  });

  it("serves another mailbox only to a delegate with full access and a .Shared read scope", async () => {
    const fake = await mailFake({ graphMail: { permissions: [{ mailbox: ALICE, delegate: DAVE, fullAccess: true }] } }, { modules: sharedModules() });
    await send(fake, await tokenFor(fake, ALICE), message(BOB, { subject: "Hers" }));
    const path = `/users/${ALICE}/mailFolders/sentitems/messages`;
    const plain = await graph(fake, "GET", path, { token: await tokenFor(fake, DAVE, ["Mail.Read"]) });
    expect(plain.status).toBe(403);
    expect(plain.body.error.code).toBe("ErrorAccessDenied");
    const shared = await graph(fake, "GET", path, { token: await tokenFor(fake, DAVE, ["Mail.Read.Shared"]) });
    expect(shared.body.value.map((m: any) => m.subject)).toEqual(["Hers"]);
    const stranger = await graph(fake, "GET", path, { token: await tokenFor(fake, BOB, ["Mail.Read.Shared"]) });
    expect(stranger.status).toBe(403);
  });
});

describe("GET messages/{id}", () => {
  it("reads one message in the caller's mailbox, with $select; another mailbox's id is 404 ErrorItemNotFound", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB, { subject: "One" }));
    const id = (await graph(fake, "GET", SENT, { token: alice })).body.value[0].id;
    const one = await graph(fake, "GET", `/me/messages/${id}`, { token: alice, query: { $select: "subject" } });
    expect(one.status).toBe(200);
    expect(one.body).toEqual({
      "@odata.context": expect.any(String),
      "@odata.etag": expect.any(String),
      id,
      subject: "One",
    });
    const bobs = await graph(fake, "GET", `/me/messages/${id}`, { token: await tokenFor(fake, BOB) });
    expect(bobs.status).toBe(404);
    expect(bobs.body).toEqual(graphErrorBody("ErrorItemNotFound", "The specified object was not found in the store."));
  });

  it("lists every folder's messages under /me/messages", async () => {
    const fake = await mailFake();
    const alice = await tokenFor(fake, ALICE);
    await send(fake, alice, message(BOB, { subject: "Out" }));
    await advance(fake, 1000);
    await send(fake, await tokenFor(fake, BOB), message(ALICE, { subject: "In" }));
    const all = await graph(fake, "GET", "/me/messages", { token: alice, query: { $select: "subject,parentFolderId" } });
    expect(all.body.value.map((m: any) => m.subject)).toEqual(["In", "Out"]);
    expect(all.body.value[0].parentFolderId).not.toBe(all.body.value[1].parentFolderId);
  });
});
