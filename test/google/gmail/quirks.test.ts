import { describe, expect, it } from "vitest";
import { alternative, ANN, auth, BASE, BOB, control, getMessage, sendOk, setup, token } from "./helpers.ts";

const SEED = {
  gmail: { sendAs: [{ account: ANN, sendAsEmail: "boss@example.test", displayName: "The Boss", verificationStatus: "accepted" }] },
};

const header = (msg: Record<string, any>, name: string) =>
  (msg.payload.headers as { name: string; value: string }[]).find((h) => h.name.toLowerCase() === name.toLowerCase())?.value;

const setQuirks = (fake: Parameters<typeof token>[0], body: unknown) => control(fake, "PUT", "/__fake/quirks", body);

describe("send_as_unverified", () => {
  it("is listed with what it reproduces", async () => {
    const { fake } = await setup();
    const state = (await (await control(fake, "GET", "/__fake/quirks")).json()) as { available: any[] };
    const info = state.available.find((q) => q.name === "send_as_unverified");
    expect(info).toMatchObject({ module: "google.gmail", intercepts: false });
    expect(info.cites).not.toBe("");
  });

  it("shows an accepted send-as alias as pending, and a send from it falls back to the account's address", async () => {
    const { fake } = await setup(SEED);
    const t = await token(fake, ANN);
    expect((await setQuirks(fake, { quirks: [{ name: "send_as_unverified" }] })).status).toBe(200);

    const list = (await (await fake.fetch(`${BASE}/settings/sendAs`, auth(t))).json()) as { sendAs: any[] };
    expect(list.sendAs.find((a) => a.sendAsEmail === "boss@example.test")).toMatchObject({ verificationStatus: "pending" });
    const one = await (await fake.fetch(`${BASE}/settings/sendAs/boss@example.test`, auth(t))).json();
    expect(one).toMatchObject({ verificationStatus: "pending" });

    const sent = await sendOk(fake, t, alternative({ from: "The Boss <boss@example.test>", to: BOB, subject: "a", text: "t", html: "h" }));
    expect(header(await getMessage(fake, t, sent.id), "From")).toBe("The Boss <ann@example.test>");

    // The stored alias is unchanged: clearing the quirk restores it.
    await setQuirks(fake, {});
    const again = await sendOk(fake, t, alternative({ from: "The Boss <boss@example.test>", to: BOB, subject: "b", text: "t", html: "h" }));
    expect(header(await getMessage(fake, t, again.id), "From")).toBe("The Boss <boss@example.test>");
  });

  it("scopes by the sending account, and spends no use on an account without an accepted alias", async () => {
    const { fake } = await setup({
      gmail: { sendAs: [...SEED.gmail.sendAs, { account: BOB, sendAsEmail: "chief@example.test", verificationStatus: "accepted" }] },
    });
    const ann = await token(fake, ANN);
    const bob = await token(fake, BOB);
    await setQuirks(fake, { quirks: [{ name: "send_as_unverified", scope: { accounts: [BOB] } }] });
    const a = await sendOk(fake, ann, alternative({ from: "boss@example.test", to: BOB, subject: "a", text: "t", html: "h" }));
    expect(header(await getMessage(fake, ann, a.id), "From")).toBe("boss@example.test");
    const b = await sendOk(fake, bob, alternative({ from: "chief@example.test", to: ANN, subject: "b", text: "t", html: "h" }));
    expect(header(await getMessage(fake, bob, b.id), "From")).toBe("Bob Example <bob@example.test>");
  });

  it("spends no use when the account has no accepted alias", async () => {
    const { fake } = await setup();
    const t = await token(fake, ANN);
    await setQuirks(fake, { quirks: [{ name: "send_as_unverified" }] });
    await fake.fetch(`${BASE}/settings/sendAs`, auth(t));
    const state = (await (await control(fake, "GET", "/__fake/quirks")).json()) as { active: any[] };
    expect(state.active[0].fired).toBe(0);
  });
});
