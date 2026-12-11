import { describe, expect, it } from "vitest";
import { ANN, BOB, GMAIL_METADATA, alternative, list, listIds, sendOk, setup, token, withIcs } from "./helpers.ts";
import { parseQuery } from "../../../src/google/gmail/query.ts";

async function threeSent() {
  const w = await setup();
  let t = await token(w.fake, ANN);
  const ids: string[] = [];
  for (const [i, subject] of ["[tagged] One", "Weekly notes", "[tagged] Two"].entries()) {
    ids.push((await sendOk(w.fake, t, alternative({ from: ANN, to: i === 1 ? "carol@example.test" : BOB, subject, text: `body ${i} keyword${i}`, html: "<p>h</p>" }))).id);
    await w.fake.handle(new Request("http://127.0.0.1/__fake/clock", { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ advanceMs: 86_400_000 }) }), { allowControl: true });
    t = await token(w.fake, ANN); // the day's jump expires the last token
  }
  return { ...w, t, ids };
}

describe("users.messages.list", () => {
  it("lists newest first as {id, threadId} stubs with a resultSizeEstimate", async () => {
    const { fake, t, ids } = await threeSent();
    const res = await list(fake, t);
    expect(res.status).toBe(200);
    const body = (await res.json()) as { messages: { id: string; threadId: string }[]; resultSizeEstimate: number };
    expect(body.messages.map((m) => m.id)).toEqual([...ids].reverse());
    expect(Object.keys(body.messages[0]!).sort()).toEqual(["id", "threadId"]);
    expect(body.resultSizeEstimate).toBe(3);
  });

  it("omits messages when nothing matches", async () => {
    const { fake, t } = await threeSent();
    const res = await list(fake, t, { q: "subject:nothing-like-this" });
    expect(await res.json()).toEqual({ resultSizeEstimate: 0 });
  });

  it("pages with maxResults and nextPageToken", async () => {
    const { fake, t, ids } = await threeSent();
    const first = (await (await list(fake, t, { maxResults: "2" })).json()) as { messages: { id: string }[]; nextPageToken: string };
    expect(first.messages.map((m) => m.id)).toEqual([ids[2], ids[1]]);
    const second = (await (await list(fake, t, { maxResults: "2", pageToken: first.nextPageToken })).json()) as { messages: { id: string }[]; nextPageToken?: string };
    expect(second.messages.map((m) => m.id)).toEqual([ids[0]]);
    expect(second.nextPageToken).toBeUndefined();
    const bad = await list(fake, t, { pageToken: "garbage" });
    expect(bad.status).toBe(400);
    expect((await list(fake, t, { maxResults: "0" })).status).toBe(400);
  });

  it("supports the common search operators", async () => {
    const { fake, t, ids } = await threeSent();
    const s = (h: number) => String(Math.floor(Date.UTC(2026, 0, 6, h) / 1000));
    expect(await listIds(fake, t, "subject:[tagged]")).toEqual([ids[2], ids[0]]);
    expect(await listIds(fake, t, `in:sent to:${BOB} subject:[tagged] after:${s(11)}`)).toEqual([ids[2]]);
    expect(await listIds(fake, t, `before:${s(11)}`)).toEqual([ids[0]]);
    expect(await listIds(fake, t, 'subject:"weekly NOTES"')).toEqual([ids[1]]);
    expect(await listIds(fake, t, "keyword1")).toEqual([ids[1]]);
    expect(await listIds(fake, t, '"body 2"')).toEqual([ids[2]]);
    expect(await listIds(fake, t, `-to:${BOB}`)).toEqual([ids[1]]);
    expect(await listIds(fake, t, `from:${ANN} in:anywhere`)).toHaveLength(3);
    expect(await listIds(fake, t, "is:unread")).toEqual([]);
    expect(await listIds(fake, t, "newer_than:3d")).toEqual([ids[2], ids[1]]);
    expect(await listIds(fake, t, "older_than:2d")).toEqual([ids[0]]);
    expect((await list(fake, t, { q: "newer_than:2h" })).status).toBe(501);
    expect(await listIds(fake, t, "after:2026/01/06")).toHaveLength(3);
    expect(await listIds(fake, t, "after:2026-01-09")).toEqual([]);
  });

  it("filters by labelIds", async () => {
    const { fake, t, ids } = await threeSent();
    expect((await list(fake, t, { labelIds: "SENT" }).then((r) => r.json())) as unknown).toMatchObject({ resultSizeEstimate: 3 });
    expect(await list(fake, t, { labelIds: "INBOX" }).then((r) => r.json())).toEqual({ resultSizeEstimate: 0 });
    expect(ids).toHaveLength(3);
  });

  it("finds attachments with has:attachment and filename:", async () => {
    const w = await setup();
    const t = await token(w.fake, ANN);
    const { id } = await sendOk(w.fake, t, withIcs({ to: BOB, subject: "x" }));
    await sendOk(w.fake, t, alternative({ to: BOB, subject: "y", text: "t", html: "h" }));
    expect(await listIds(w.fake, t, "has:attachment")).toEqual([id]);
    expect(await listIds(w.fake, t, "filename:ics")).toEqual([id]);
  });

  it("refuses q under the metadata scope, as Gmail does", async () => {
    const w = await setup();
    const t = await token(w.fake, ANN, [GMAIL_METADATA]);
    const res = await list(w.fake, t, { q: "in:sent" });
    expect(res.status).toBe(403);
    expect(await res.json()).toMatchObject({ error: { code: 403, message: "Metadata scope does not support 'q' parameter" } });
    expect((await list(w.fake, t)).status).toBe(200);
  });

  it("answers 501 for search syntax it doesn't model", async () => {
    const w = await setup();
    const t = await token(w.fake, ANN);
    for (const q of ["a OR b", "{a b}", "(a b)", "larger:10M", "category:primary", "in:spam"]) {
      const res = await list(w.fake, t, { q });
      expect(res.status, q).toBe(501);
      expect(await res.json()).toMatchObject({ error: "fake_unimplemented" });
    }
  });
});

describe("parseQuery", () => {
  it("splits on whitespace, keeping quoted phrases together", () => {
    expect(parseQuery('in:sent subject:"a b" -from:x@example.test word').map((t) => [t.negated, t.operator, t.value])).toEqual([
      [false, "in", "sent"],
      [false, "subject", "a b"],
      [true, "from", "x@example.test"],
      [false, null, "word"],
    ]);
  });
});
