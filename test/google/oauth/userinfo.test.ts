import { describe, expect, it } from "vitest";
import { GMAIL_SEND, USERINFO_OIDC, USERINFO_V2, bearer, control, setup, signIn } from "./helpers.ts";

describe("GET www.googleapis.com/oauth2/v2/userinfo", () => {
  it("returns id, email and verified_email for the email scope", async () => {
    const fake = await setup();
    const t = await signIn(fake, { scope: "email" });
    const res = await fake.fetch(USERINFO_V2, bearer(t.access_token));
    expect(res.status).toBe(200);
    const alice = fake.store.directory.findAccount("google", "alice@example.test")!;
    expect(await res.json()).toEqual({ id: alice.subject, email: "alice@example.test", verified_email: true });
  });

  it("adds the profile fields and hd when granted", async () => {
    const fake = await setup();
    const a = await signIn(fake, { scope: "email profile" });
    expect(await (await fake.fetch(USERINFO_V2, bearer(a.access_token))).json()).toMatchObject({
      name: "Alice Example",
      given_name: "Alice",
      family_name: "Example",
    });
    const b = await signIn(fake, { scope: "email", login_hint: "bob@work.example.test" });
    expect(await (await fake.fetch(USERINFO_V2, bearer(b.access_token))).json()).toMatchObject({ hd: "work.example.test" });
  });

  it("reports an unverified email as the account says", async () => {
    const fake = await setup();
    await control(fake, "POST", "/__fake/seed", { googleOAuth: { accounts: [{ email: "u@example.test", verifiedEmail: false }] } });
    const t = await signIn(fake, { scope: "email", login_hint: "u@example.test" });
    expect(await (await fake.fetch(USERINFO_V2, bearer(t.access_token))).json()).toMatchObject({ verified_email: false });
  });

  it("refuses a missing, unknown or expired token with Google's 401", async () => {
    const fake = await setup();
    const missing = await fake.fetch(USERINFO_V2);
    expect(missing.status).toBe(401);
    expect(await missing.json()).toMatchObject({ error: { code: 401, status: "UNAUTHENTICATED" } });

    const unknown = await fake.fetch(USERINFO_V2, bearer("ya29.nope"));
    expect(unknown.status).toBe(401);
    expect(unknown.headers.get("www-authenticate")).toBe('Bearer realm="https://accounts.google.com/", error="invalid_token"');

    const t = await signIn(fake);
    await control(fake, "POST", "/__fake/clock", { advanceMs: 3599 * 1000 });
    expect((await fake.fetch(USERINFO_V2, bearer(t.access_token))).status).toBe(401);
  });

  it("refuses a token without an identity scope with 403", async () => {
    const fake = await setup();
    const t = await signIn(fake, { scope: GMAIL_SEND });
    const res = await fake.fetch(USERINFO_V2, bearer(t.access_token));
    expect(res.status).toBe(403);
    expect(await res.json()).toMatchObject({ error: { code: 403, status: "PERMISSION_DENIED" } });
  });
});

describe("GET openidconnect.googleapis.com/v1/userinfo", () => {
  it("returns the OIDC claims", async () => {
    const fake = await setup();
    const t = await signIn(fake, { scope: "openid email profile" });
    const res = await fake.fetch(USERINFO_OIDC, bearer(t.access_token));
    expect(res.status).toBe(200);
    const alice = fake.store.directory.findAccount("google", "alice@example.test")!;
    expect(await res.json()).toEqual({
      sub: alice.subject,
      name: "Alice Example",
      given_name: "Alice",
      family_name: "Example",
      email: "alice@example.test",
      email_verified: true,
    });
  });

  it("omits the email claims without the email scope", async () => {
    const fake = await setup();
    const t = await signIn(fake, { scope: "openid" });
    const alice = fake.store.directory.findAccount("google", "alice@example.test")!;
    expect(await (await fake.fetch(USERINFO_OIDC, bearer(t.access_token))).json()).toEqual({ sub: alice.subject });
  });

  it("answers an invalid token with the OAuth error body", async () => {
    const fake = await setup();
    const res = await fake.fetch(USERINFO_OIDC, bearer("ya29.nope"));
    expect(res.status).toBe(401);
    expect(await res.json()).toEqual({ error: "invalid_request", error_description: "Invalid Credentials" });
  });
});
