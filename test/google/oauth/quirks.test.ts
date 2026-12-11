import { describe, expect, it } from "vitest";
import { authorize, bearer, CAL_EVENTS, control, decodeJwt, exchange, form, setup, signIn, TOKEN, USERINFO_EMAIL, USERINFO_V2, WEB, type TokenBody } from "./helpers.ts";
import type { Fake } from "../../../src/index.ts";

function refresh(fake: Fake, token: string): Promise<Response> {
  return fake.fetch(TOKEN, form({ grant_type: "refresh_token", refresh_token: token, client_id: WEB.clientId, client_secret: WEB.clientSecret }));
}

async function setQuirks(fake: Fake, quirks: unknown[]): Promise<void> {
  const res = await control(fake, "PUT", "/__fake/quirks", { quirks });
  if (res.status !== 200) throw new Error(`quirks refused: ${await res.text()}`);
}

describe("refresh_invalid_grant (Google)", () => {
  it("answers a refresh with invalid_grant 'Token has been expired or revoked.', scoped by account; the grant itself is untouched", async () => {
    const fake = await setup();
    const alice = await signIn(fake);
    const bob = await signIn(fake, { login_hint: "bob@work.example.test" });
    await setQuirks(fake, [{ name: "refresh_invalid_grant", scope: { accounts: ["alice@example.test"] }, times: 1 }]);

    const res = await refresh(fake, alice.refresh_token!);
    expect(res.status).toBe(400);
    expect(res.headers.get("cache-control")).toContain("no-store");
    expect(await res.json()).toEqual({ error: "invalid_grant", error_description: "Token has been expired or revoked." });
    expect((await refresh(fake, bob.refresh_token!)).status).toBe(200);
    // Spent (times: 1): the next refresh works, the grant was never revoked.
    expect((await refresh(fake, alice.refresh_token!)).status).toBe(200);
  });

  it("leaves the authorization-code exchange alone", async () => {
    const fake = await setup();
    await setQuirks(fake, [{ name: "refresh_invalid_grant" }]);
    const q = await authorize(fake);
    expect((await exchange(fake, q.get("code")!)).status).toBe(200);
  });
});

describe("refresh_interaction_required (Google)", () => {
  it("answers a refresh with Google's reauth error (invalid_grant, error_subtype invalid_rapt)", async () => {
    const fake = await setup();
    const alice = await signIn(fake);
    await setQuirks(fake, [{ name: "refresh_interaction_required" }]);
    const res = await refresh(fake, alice.refresh_token!);
    expect(res.status).toBe(400);
    expect(await res.json()).toEqual({
      error: "invalid_grant",
      error_description: "reauth related error (invalid_rapt)",
      error_uri: "https://support.google.com/a/answer/9368756",
      error_subtype: "invalid_rapt",
    });
  });
});

describe("partial_scope_grant (Google)", () => {
  it("grants fewer scopes on the consent page: the redirect, token response, id_token and userinfo all reflect it", async () => {
    const fake = await setup();
    await setQuirks(fake, [{ name: "partial_scope_grant", params: { scopes: [CAL_EVENTS, "email"] } }]);
    const q = await authorize(fake);
    expect(q.get("scope")).toBe("openid");
    const t = (await (await exchange(fake, q.get("code")!)).json()) as TokenBody;
    expect(t.scope).toBe("openid");
    expect(decodeJwt(t.id_token!).claims.email).toBeUndefined();
    const info = await fake.fetch(USERINFO_V2, bearer(t.access_token));
    expect(info.status).toBe(200);
    expect(((await info.json()) as Record<string, unknown>).email).toBeUndefined();
  });

  it("only applies when the consent page is shown, and ignores scopes Google doesn't model", async () => {
    const fake = await setup();
    await signIn(fake);
    await setQuirks(fake, [{ name: "partial_scope_grant", params: { scopes: [CAL_EVENTS, "https://graph.microsoft.com/Calendars.ReadWrite"] } }]);
    // Already covered, no prompt: no consent page, so nothing is withheld.
    expect((await authorize(fake)).get("scope")).toBe(`openid ${USERINFO_EMAIL} ${CAL_EVENTS}`);
    expect((await authorize(fake, { prompt: "consent" })).get("scope")).toBe(`openid ${USERINFO_EMAIL}`);
  });

  it("refuses bad params", async () => {
    const fake = await setup();
    for (const params of [undefined, {}, { scopes: [] }, { scopes: [""] }, { scopes: "x" }, { scopes: ["x"], other: 1 }]) {
      const res = await control(fake, "PUT", "/__fake/quirks", { quirks: [{ name: "partial_scope_grant", params }] });
      expect(res.status, JSON.stringify(params)).toBe(400);
    }
  });
});
