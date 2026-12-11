import { describe, expect, it } from "vitest";
import { AUTH, CAL_ACLS, CAL_EVENTS, DESKTOP, USERINFO_EMAIL, WEB, authorize, authorizeUrl, control, setup, signIn } from "./helpers.ts";

async function page(res: Response): Promise<string> {
  expect(res.headers.get("content-type")).toMatch(/^text\/html/);
  return res.text();
}

describe("GET accounts.google.com/o/oauth2/v2/auth", () => {
  it("auto-approves the login_hint account and redirects with code, state and Google's extra params", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ login_hint: "alice@example.test", prompt: "consent" }));
    expect(res.status).toBe(302);
    const loc = new URL(res.headers.get("location")!);
    expect(`${loc.origin}${loc.pathname}`).toBe(WEB.redirect);
    expect(loc.searchParams.get("state")).toBe("st-1");
    expect(loc.searchParams.get("code")).toMatch(/^4\/0[A-Za-z0-9_-]{40,}$/);
    expect(loc.searchParams.get("scope")).toBe(`openid ${USERINFO_EMAIL} ${CAL_EVENTS}`);
    expect(loc.searchParams.get("authuser")).toBe("0");
    expect(loc.searchParams.get("prompt")).toBe("consent");
    expect(loc.searchParams.has("hd")).toBe(false);
  });

  it("adds hd for a Workspace account", async () => {
    const fake = await setup();
    const q = await authorize(fake, { login_hint: "bob@work.example.test" });
    expect(q.get("hd")).toBe("work.example.test");
  });

  it("accepts the subject id as login_hint", async () => {
    const fake = await setup();
    const alice = fake.store.directory.findAccount("google", "alice@example.test")!;
    const q = await authorize(fake, { login_hint: alice.subject });
    expect(q.get("code")).toBeTruthy();
  });

  it("signs in as the next sign-in account when there is no login_hint, once", async () => {
    const fake = await setup();
    await control(fake, "PUT", "/__fake/next-sign-in", { address: "bob@work.example.test" });
    const res = await fake.fetch(authorizeUrl({}));
    expect(res.status).toBe(302);
    expect(new URL(res.headers.get("location")!).searchParams.get("hd")).toBe("work.example.test");
    const again = await fake.fetch(authorizeUrl({}));
    expect(again.status).toBe(400);
    expect(await again.json()).toMatchObject({ error: "fake_no_sign_in" });
  });

  it("lets login_hint win and leaves the next sign-in pending", async () => {
    const fake = await setup();
    await control(fake, "PUT", "/__fake/next-sign-in", { address: "bob@work.example.test" });
    const q = await authorize(fake, { login_hint: "alice@example.test" });
    expect(q.has("hd")).toBe(false);
    const pending = (await (await control(fake, "GET", "/__fake/next-sign-in")).json()) as { nextSignIn: { address: string } };
    expect(pending.nextSignIn.address).toBe("bob@work.example.test");
  });

  it("refuses a login_hint no fake account answers to", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ login_hint: "nobody@example.test" }));
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ error: "fake_unknown_account" });
  });

  it("shows Google's invalid_client page for an unknown client", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ client_id: "nope", login_hint: "alice@example.test" }));
    expect(res.status).toBe(401);
    expect(await page(res)).toContain("Error 401: invalid_client");
  });

  it("shows redirect_uri_mismatch for an unregistered web redirect URI", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ redirect_uri: `${WEB.redirect}/`, login_hint: "alice@example.test" }));
    expect(res.status).toBe(400);
    expect(await page(res)).toContain("Error 400: redirect_uri_mismatch");
  });

  it("lets an installed client use any loopback port", async () => {
    const fake = await setup();
    for (const redirect of ["http://127.0.0.1:53123/callback", "http://localhost:8123", "http://[::1]:9000/cb"]) {
      const q = await authorize(fake, { client_id: DESKTOP.clientId, redirect_uri: redirect });
      expect(q.get("code")).toBeTruthy();
    }
    const res = await fake.fetch(authorizeUrl({ client_id: DESKTOP.clientId, redirect_uri: "https://evil.example.test/cb", login_hint: "alice@example.test" }));
    expect(res.status).toBe(400);
    expect(await page(res)).toContain("redirect_uri_mismatch");
  });

  it.each([
    ["missing scope", { scope: "" }, "invalid_request"],
    ["an unknown scope", { scope: "openid sparkles" }, "invalid_scope"],
    ["an unsupported response_type", { response_type: "banana" }, "unsupported_response_type"],
    ["a bad access_type", { access_type: "forever" }, "invalid_request"],
    ["prompt none with consent", { prompt: "none consent" }, "invalid_request"],
    ["an unknown prompt", { prompt: "login" }, "invalid_request"],
    ["a bad include_granted_scopes", { include_granted_scopes: "yes" }, "invalid_request"],
    ["a challenge method without a challenge", { code_challenge_method: "S256" }, "invalid_request"],
    ["an unknown challenge method", { code_challenge: "a".repeat(43), code_challenge_method: "S512" }, "invalid_request"],
    ["a short code challenge", { code_challenge: "abc", code_challenge_method: "S256" }, "invalid_request"],
    ["a missing response_type", { response_type: "" }, "invalid_request"],
  ])("shows an error page for %s", async (_what, params, code) => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ login_hint: "alice@example.test", ...params }));
    expect(res.status).toBe(400);
    expect(await page(res)).toContain(`Error 400: ${code}`);
  });

  it("answers 501 for an implicit-flow response_type it does not model", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ login_hint: "alice@example.test", response_type: "token" }));
    expect(res.status).toBe(501);
  });

  it("answers 501 for a googleapis scope it does not model", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ login_hint: "alice@example.test", scope: "https://www.googleapis.com/auth/drive" }));
    expect(res.status).toBe(501);
  });

  it("answers 501 for an undeclared query parameter", async () => {
    const fake = await setup();
    const res = await fake.fetch(`${authorizeUrl({ login_hint: "alice@example.test" })}&enable_granular_consent=true`);
    expect(res.status).toBe(501);
  });

  it("redirects with access_denied when the account declines consent", async () => {
    const fake = await setup();
    await control(fake, "PUT", "/__fake/google/oauth/consent", { address: "alice@example.test", denyConsent: true });
    const q = await authorize(fake);
    expect(q.get("error")).toBe("access_denied");
    expect(q.get("state")).toBe("st-1");
    expect(q.has("code")).toBe(false);
  });

  it("drops the account's unticked scopes from the grant (partial consent)", async () => {
    const fake = await setup();
    await control(fake, "PUT", "/__fake/google/oauth/consent", { address: "alice@example.test", deniedScopes: [CAL_ACLS] });
    const q = await authorize(fake, { scope: `openid email ${CAL_EVENTS} ${CAL_ACLS}` });
    expect(q.get("scope")).toBe(`openid ${USERINFO_EMAIL} ${CAL_EVENTS}`);
  });

  it("with prompt=none redirects consent_required until a grant covers the scopes", async () => {
    const fake = await setup();
    const q = await authorize(fake, { prompt: "none" });
    expect(q.get("error")).toBe("consent_required");
    await signIn(fake);
    const ok = await authorize(fake, { prompt: "none" });
    expect(ok.get("code")).toBeTruthy();
    expect(ok.get("prompt")).toBe("none");
    const wider = await authorize(fake, { prompt: "none", scope: `openid ${CAL_ACLS}` });
    expect(wider.get("error")).toBe("consent_required");
  });

  it("with prompt=none and nobody to sign in redirects login_required", async () => {
    const fake = await setup();
    const res = await fake.fetch(authorizeUrl({ prompt: "none" }));
    expect(res.status).toBe(302);
    expect(new URL(res.headers.get("location")!).searchParams.get("error")).toBe("login_required");
  });

  it("keeps the redirect URI's own query parameters", async () => {
    const fake = await setup();
    const q = await authorize(fake, { client_id: DESKTOP.clientId, redirect_uri: "http://127.0.0.1:5000/cb?flow=x" });
    expect(q.get("flow")).toBe("x");
    expect(q.get("code")).toBeTruthy();
  });

  it("is only a GET", async () => {
    const fake = await setup();
    const res = await fake.fetch(AUTH, { method: "POST" });
    expect(res.status).toBe(501);
  });
});
