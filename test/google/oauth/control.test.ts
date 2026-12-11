import { describe, expect, it } from "vitest";
import { CAL_EVENTS, TOKEN, USERINFO_V2, WEB, bearer, control, form, setup, signIn, type TokenBody } from "./helpers.ts";

describe("google oauth control calls", () => {
  it("mints a grant directly, skipping the browser dance", async () => {
    const fake = await setup();
    const res = await control(fake, "POST", "/__fake/google/oauth/grants", {
      address: "alice@example.test",
      clientId: WEB.clientId,
      scopes: ["email", CAL_EVENTS],
    });
    expect(res.status).toBe(200);
    const t = (await res.json()) as TokenBody;
    expect(t.scope).toBe(`https://www.googleapis.com/auth/userinfo.email ${CAL_EVENTS}`);
    expect(t.refresh_token).toMatch(/^1\/\/0/);
    expect((await fake.fetch(USERINFO_V2, bearer(t.access_token))).status).toBe(200);
    const r = await fake.fetch(
      TOKEN,
      form({ grant_type: "refresh_token", refresh_token: t.refresh_token!, client_id: WEB.clientId, client_secret: WEB.clientSecret }),
    );
    expect(r.status).toBe(200);
  });

  it.each([
    ["an unknown account", { address: "x@example.test", clientId: WEB.clientId, scopes: ["email"] }],
    ["an unknown client", { address: "alice@example.test", clientId: "nope", scopes: ["email"] }],
    ["an unknown scope", { address: "alice@example.test", clientId: WEB.clientId, scopes: ["sparkles"] }],
    ["no scopes", { address: "alice@example.test", clientId: WEB.clientId, scopes: [] }],
  ])("refuses to mint a grant for %s", async (_what, body) => {
    const fake = await setup();
    expect((await control(fake, "POST", "/__fake/google/oauth/grants", body)).status).toBe(400);
  });

  it("revokes one account's grants, or everyone's", async () => {
    const fake = await setup();
    const alice = await signIn(fake);
    const bob = await signIn(fake, { login_hint: "bob@work.example.test" });
    const one = await control(fake, "POST", "/__fake/google/oauth/revoke-grants", { address: "alice@example.test" });
    expect(await one.json()).toEqual({ revoked: 1 });
    expect((await fake.fetch(USERINFO_V2, bearer(alice.access_token))).status).toBe(401);
    expect((await fake.fetch(USERINFO_V2, bearer(bob.access_token))).status).toBe(200);
    const all = await control(fake, "POST", "/__fake/google/oauth/revoke-grants", {});
    expect(await all.json()).toEqual({ revoked: 1 });
    expect((await fake.fetch(USERINFO_V2, bearer(bob.access_token))).status).toBe(401);
  });

  it("expires access tokens now while refresh keeps working", async () => {
    const fake = await setup();
    const t = await signIn(fake);
    const res = await control(fake, "POST", "/__fake/google/oauth/expire-access-tokens", { address: "alice@example.test" });
    expect(await res.json()).toEqual({ expired: 1 });
    expect((await fake.fetch(USERINFO_V2, bearer(t.access_token))).status).toBe(401);
    const r = await fake.fetch(
      TOKEN,
      form({ grant_type: "refresh_token", refresh_token: t.refresh_token!, client_id: WEB.clientId, client_secret: WEB.clientSecret }),
    );
    const fresh = (await r.json()) as TokenBody;
    expect((await fake.fetch(USERINFO_V2, bearer(fresh.access_token))).status).toBe(200);
  });

  it("sets and clears an account's consent behaviour", async () => {
    const fake = await setup();
    const set = await control(fake, "PUT", "/__fake/google/oauth/consent", { address: "alice@example.test", deniedScopes: [CAL_EVENTS] });
    expect(await set.json()).toEqual({ address: "alice@example.test", deniedScopes: [CAL_EVENTS], denyConsent: false });
    expect((await signIn(fake)).scope).not.toContain(CAL_EVENTS);
    await control(fake, "PUT", "/__fake/google/oauth/consent", { address: "alice@example.test", deniedScopes: [] });
    expect((await signIn(fake, { prompt: "consent" })).scope).toContain(CAL_EVENTS);
  });

  it.each([
    ["an unknown account", { address: "x@example.test" }],
    ["a basic scope", { address: "alice@example.test", deniedScopes: ["email"] }],
    ["an unknown field", { address: "alice@example.test", colour: "red" }],
  ])("refuses a consent change for %s", async (_what, body) => {
    const fake = await setup();
    expect((await control(fake, "PUT", "/__fake/google/oauth/consent", body)).status).toBe(400);
  });
});
