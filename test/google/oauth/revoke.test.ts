import { describe, expect, it } from "vitest";
import { REVOKE, TOKEN, USERINFO_V2, WEB, bearer, control, form, setup, signIn } from "./helpers.ts";

function refresh(fake: Awaited<ReturnType<typeof setup>>, token: string) {
  return fake.fetch(TOKEN, form({ grant_type: "refresh_token", refresh_token: token, client_id: WEB.clientId, client_secret: WEB.clientSecret }));
}

describe("POST oauth2.googleapis.com/revoke", () => {
  it("revokes the whole grant when given the refresh token", async () => {
    const fake = await setup();
    const t = await signIn(fake);
    const res = await fake.fetch(REVOKE, form({ token: t.refresh_token! }));
    expect(res.status).toBe(200);
    expect((await refresh(fake, t.refresh_token!)).status).toBe(400);
    expect((await fake.fetch(USERINFO_V2, bearer(t.access_token))).status).toBe(401);
  });

  it("revokes the whole grant when given an access token, and takes ?token=", async () => {
    const fake = await setup();
    const t = await signIn(fake);
    const res = await fake.fetch(`${REVOKE}?token=${encodeURIComponent(t.access_token)}`, form({}));
    expect(res.status).toBe(200);
    expect((await refresh(fake, t.refresh_token!)).status).toBe(400);
  });

  it("answers invalid_token for an already revoked, unknown or expired token", async () => {
    const fake = await setup();
    const t = await signIn(fake);
    await fake.fetch(REVOKE, form({ token: t.refresh_token! }));
    const again = await fake.fetch(REVOKE, form({ token: t.refresh_token! }));
    expect(again.status).toBe(400);
    expect(await again.json()).toEqual({ error: "invalid_token", error_description: "Token expired or revoked" });

    const t2 = await signIn(fake, { prompt: "consent" });
    await control(fake, "POST", "/__fake/clock", { advanceMs: 3600 * 1000 });
    expect((await fake.fetch(REVOKE, form({ token: t2.access_token }))).status).toBe(400);
    expect((await refresh(fake, t2.refresh_token!)).status).toBe(200);
  });

  it("refuses a request without a token", async () => {
    const fake = await setup();
    const res = await fake.fetch(REVOKE, form({}));
    expect(res.status).toBe(400);
    expect(((await res.json()) as { error: string }).error).toBe("invalid_request");
  });

  it("leaves other clients' and accounts' grants alone", async () => {
    const fake = await setup();
    const alice = await signIn(fake);
    const bob = await signIn(fake, { login_hint: "bob@work.example.test" });
    await fake.fetch(REVOKE, form({ token: alice.refresh_token! }));
    expect((await refresh(fake, bob.refresh_token!)).status).toBe(200);
  });

  it("makes the next sign-in a first consent again (a refresh token without prompt=consent)", async () => {
    const fake = await setup();
    const t = await signIn(fake);
    await fake.fetch(REVOKE, form({ token: t.refresh_token! }));
    expect((await signIn(fake)).refresh_token).toBeDefined();
  });
});
