import { describe, expect, it } from "vitest";
import { ANN, BASE, BOB, GMAIL_SEND, GMAIL_SETTINGS, auth, control, setup, token } from "./helpers.ts";

const SEED = {
  gmail: {
    sendAs: [
      { account: ANN, sendAsEmail: "Boss@Example.test", displayName: "The Boss", verificationStatus: "accepted", treatAsAlias: true },
      { account: ANN, sendAsEmail: "pending@example.test", verificationStatus: "pending" },
    ],
  },
};

describe("users.settings.sendAs", () => {
  it("lists the primary address and the seeded aliases with their verificationStatus", async () => {
    const { fake } = await setup(SEED);
    const t = await token(fake, ANN, [GMAIL_SETTINGS]);
    const res = await fake.fetch(`${BASE}/settings/sendAs`, auth(t));
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({
      sendAs: [
        { sendAsEmail: ANN, displayName: "Ann Example", replyToAddress: "", signature: "", isPrimary: true, isDefault: true },
        { sendAsEmail: "boss@example.test", displayName: "The Boss", replyToAddress: "", signature: "", isDefault: false, treatAsAlias: true, verificationStatus: "accepted" },
        { sendAsEmail: "pending@example.test", displayName: "", replyToAddress: "", signature: "", isDefault: false, treatAsAlias: false, verificationStatus: "pending" },
      ],
    });
    const bob = await token(fake, BOB, [GMAIL_SETTINGS]);
    expect(((await (await fake.fetch(`${BASE}/settings/sendAs`, auth(bob))).json()) as { sendAs: unknown[] }).sendAs).toHaveLength(1);
  });

  it("gets one alias by address, 404 for an unknown one", async () => {
    const { fake } = await setup(SEED);
    const t = await token(fake, ANN, [GMAIL_SETTINGS]);
    const one = await fake.fetch(`${BASE}/settings/sendAs/BOSS@example.test`, auth(t));
    expect(await one.json()).toMatchObject({ sendAsEmail: "boss@example.test", verificationStatus: "accepted" });
    const primary = await fake.fetch(`${BASE}/settings/sendAs/${ANN}`, auth(t));
    expect(await primary.json()).toMatchObject({ isPrimary: true });
    expect((await fake.fetch(`${BASE}/settings/sendAs/nobody@example.test`, auth(t))).status).toBe(404);
  });

  it("answers 403 to a token without a settings or read scope (the probe's scope_missing)", async () => {
    const { fake } = await setup(SEED);
    const t = await token(fake, ANN, [GMAIL_SEND]);
    const res = await fake.fetch(`${BASE}/settings/sendAs`, auth(t));
    expect(res.status).toBe(403);
    expect(await res.json()).toMatchObject({ error: { code: 403, status: "PERMISSION_DENIED" } });
  });
});

describe("gmail seed section", () => {
  it("refuses unknown accounts, fields and statuses, all or nothing", async () => {
    const { fake } = await setup();
    for (const gmail of [
      { sendAs: [{ account: "nobody@example.test", sendAsEmail: "x@example.test" }] },
      { sendAs: [{ account: ANN, sendAsEmail: "x@example.test", verificationStatus: "maybe" }] },
      { sendAs: [{ account: ANN, sendAsEmail: ANN }] },
      { sendAs: [{ account: ANN, sendAsEmail: "x@example.test", colour: "red" }] },
      { messages: [{ account: ANN, labelIds: ["SPAM"] }] },
      { other: [] },
    ]) {
      const res = await control(fake, "POST", "/__fake/seed", { gmail });
      expect(res.status, JSON.stringify(gmail)).toBe(400);
    }
    const t = await token(fake, ANN, [GMAIL_SETTINGS]);
    expect(((await (await fake.fetch(`${BASE}/settings/sendAs`, auth(t))).json()) as { sendAs: unknown[] }).sendAs).toHaveLength(1);
  });

  it("survives a snapshot round trip", async () => {
    const { fake } = await setup(SEED);
    const snap = await (await control(fake, "GET", "/__fake/snapshot")).json();
    await control(fake, "POST", "/__fake/reset", {});
    const put = await fake.handle(new Request("http://127.0.0.1/__fake/snapshot", { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify(snap) }), { allowControl: true });
    expect(put.status).toBe(200);
    const t = await token(fake, ANN, [GMAIL_SETTINGS]);
    expect(((await (await fake.fetch(`${BASE}/settings/sendAs`, auth(t))).json()) as { sendAs: unknown[] }).sendAs).toHaveLength(3);
  });
});
