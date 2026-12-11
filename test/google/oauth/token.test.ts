import { describe, expect, it } from "vitest";
import {
  CAL_ACLS,
  CAL_EVENTS,
  DESKTOP,
  GMAIL_SEND,
  TOKEN,
  USERINFO_EMAIL,
  WEB,
  authorize,
  b64url,
  control,
  decodeJwt,
  exchange,
  form,
  s256,
  setup,
  signIn,
  type TokenBody,
} from "./helpers.ts";

async function oauthError(res: Response): Promise<{ error: string; error_description: string }> {
  return (await res.json()) as { error: string; error_description: string };
}

describe("POST oauth2.googleapis.com/token, authorization_code", () => {
  it("returns Google's token response, with a refresh token on first offline consent", async () => {
    const fake = await setup();
    const q = await authorize(fake);
    const res = await exchange(fake, q.get("code")!);
    expect(res.status).toBe(200);
    expect(res.headers.get("cache-control")).toContain("no-store");
    expect(res.headers.get("pragma")).toBe("no-cache");
    const t = (await res.json()) as TokenBody;
    expect(Object.keys(t).sort()).toEqual(["access_token", "expires_in", "id_token", "refresh_token", "scope", "token_type"]);
    expect(t.access_token).toMatch(/^ya29\.[A-Za-z0-9_-]{100,}$/);
    expect(t.refresh_token).toMatch(/^1\/\/0[A-Za-z0-9_-]{60,}$/);
    expect(t.expires_in).toBe(3599);
    expect(t.token_type).toBe("Bearer");
    expect(t.scope).toBe(`openid ${USERINFO_EMAIL} ${CAL_EVENTS}`);
  });

  it("issues a well-formed RS256-shaped id_token with Google's claims", async () => {
    const fake = await setup();
    const q = await authorize(fake, { nonce: "n-123" });
    const t = (await (await exchange(fake, q.get("code")!)).json()) as TokenBody;
    const { header, claims, signature } = decodeJwt(t.id_token!);
    expect(header).toMatchObject({ alg: "RS256", typ: "JWT" });
    expect(header.kid).toMatch(/^[0-9a-f]{40}$/);
    expect(signature).toMatch(/^[A-Za-z0-9_-]{300,}$/);
    const alice = fake.store.directory.findAccount("google", "alice@example.test")!;
    const iat = Math.floor(fake.clock.now() / 1000);
    expect(claims).toEqual({
      iss: "https://accounts.google.com",
      azp: WEB.clientId,
      aud: WEB.clientId,
      sub: alice.subject,
      email: "alice@example.test",
      email_verified: true,
      at_hash: b64url(new Uint8Array(await crypto.subtle.digest("SHA-256", new TextEncoder().encode(t.access_token))).slice(0, 16)),
      nonce: "n-123",
      iat,
      exp: iat + 3600,
    });
  });

  it("puts profile claims and hd in the id_token when granted", async () => {
    const fake = await setup();
    const q = await authorize(fake, { login_hint: "bob@work.example.test", scope: "openid email profile" });
    const t = (await (await exchange(fake, q.get("code")!)).json()) as TokenBody;
    expect(decodeJwt(t.id_token!).claims).toMatchObject({ hd: "work.example.test", name: "Bob Work" });
  });

  it("issues no id_token without openid, and no refresh token for online access", async () => {
    const fake = await setup();
    const t = await signIn(fake, { scope: `email ${GMAIL_SEND}`, access_type: "online" });
    expect(t.id_token).toBeUndefined();
    expect(t.refresh_token).toBeUndefined();
    expect(t.scope).toBe(`${USERINFO_EMAIL} ${GMAIL_SEND}`);
  });

  it("issues a refresh token again only when consent is prompted", async () => {
    const fake = await setup();
    expect((await signIn(fake)).refresh_token).toBeDefined();
    expect((await signIn(fake)).refresh_token).toBeUndefined();
    expect((await signIn(fake, { prompt: "consent select_account" })).refresh_token).toBeDefined();
  });

  it("adds previously granted scopes with include_granted_scopes=true", async () => {
    const fake = await setup();
    await signIn(fake, { scope: `openid ${CAL_ACLS}` });
    const t = await signIn(fake, { scope: `email ${GMAIL_SEND}`, include_granted_scopes: "true", prompt: "consent" });
    expect(t.scope).toBe(`openid ${CAL_ACLS} ${USERINFO_EMAIL} ${GMAIL_SEND}`);
    const narrow = await signIn(fake, { scope: GMAIL_SEND, prompt: "consent" });
    expect(narrow.scope).toBe(GMAIL_SEND);
  });

  it("grants only the scopes the account ticks", async () => {
    const fake = await setup();
    await control(fake, "PUT", "/__fake/google/oauth/consent", { address: "alice@example.test", deniedScopes: [GMAIL_SEND] });
    const t = await signIn(fake, { scope: `openid email ${GMAIL_SEND} ${CAL_EVENTS}` });
    expect(t.scope).toBe(`openid ${USERINFO_EMAIL} ${CAL_EVENTS}`);
  });

  describe("PKCE", () => {
    const verifier = "v".repeat(20) + "-._~" + "0123456789abcdefghijklmnop";

    it("accepts the matching S256 verifier", async () => {
      const fake = await setup();
      const q = await authorize(fake, { code_challenge: await s256(verifier), code_challenge_method: "S256" });
      expect((await exchange(fake, q.get("code")!, { code_verifier: verifier })).status).toBe(200);
    });

    it("accepts a plain challenge, the default method", async () => {
      const fake = await setup();
      const q = await authorize(fake, { code_challenge: verifier });
      expect((await exchange(fake, q.get("code")!, { code_verifier: verifier })).status).toBe(200);
    });

    it("refuses a missing verifier", async () => {
      const fake = await setup();
      const q = await authorize(fake, { code_challenge: await s256(verifier), code_challenge_method: "S256" });
      const res = await exchange(fake, q.get("code")!);
      expect(res.status).toBe(400);
      expect(await oauthError(res)).toEqual({ error: "invalid_grant", error_description: "Missing code verifier." });
    });

    it("refuses a wrong verifier", async () => {
      const fake = await setup();
      const q = await authorize(fake, { code_challenge: await s256(verifier), code_challenge_method: "S256" });
      const res = await exchange(fake, q.get("code")!, { code_verifier: `${verifier}x` });
      expect(res.status).toBe(400);
      expect(await oauthError(res)).toEqual({ error: "invalid_grant", error_description: "Invalid code verifier." });
    });

    it("refuses a verifier for a code issued without a challenge", async () => {
      const fake = await setup();
      const q = await authorize(fake);
      const res = await exchange(fake, q.get("code")!, { code_verifier: verifier });
      expect(res.status).toBe(400);
      expect((await oauthError(res)).error).toBe("invalid_request");
    });
  });

  it("is single use, also under concurrent exchanges", async () => {
    const fake = await setup();
    const q = await authorize(fake);
    const code = q.get("code")!;
    const results = await Promise.all([exchange(fake, code), exchange(fake, code), exchange(fake, code)]);
    expect(results.map((r) => r.status).sort()).toEqual([200, 400, 400]);
    const again = await exchange(fake, code);
    expect(again.status).toBe(400);
    expect(await oauthError(again)).toEqual({ error: "invalid_grant", error_description: "Bad Request" });
  });

  it("expires a code after ten minutes on the fake clock", async () => {
    const fake = await setup();
    const q = await authorize(fake);
    await control(fake, "POST", "/__fake/clock", { advanceMs: 10 * 60 * 1000 + 1 });
    const res = await exchange(fake, q.get("code")!);
    expect(res.status).toBe(400);
    expect((await oauthError(res)).error).toBe("invalid_grant");
  });

  it("refuses a malformed code", async () => {
    const fake = await setup();
    const res = await exchange(fake, "garbage");
    expect(await oauthError(res)).toEqual({ error: "invalid_grant", error_description: "Malformed auth code." });
  });

  it("refuses a different redirect_uri", async () => {
    const fake = await setup();
    const q = await authorize(fake, { client_id: DESKTOP.clientId, redirect_uri: "http://127.0.0.1:5000/cb" });
    const res = await exchange(fake, q.get("code")!, {
      client_id: DESKTOP.clientId,
      client_secret: DESKTOP.clientSecret,
      redirect_uri: "http://127.0.0.1:5001/cb",
    });
    expect(res.status).toBe(400);
    expect(await oauthError(res)).toEqual({ error: "redirect_uri_mismatch", error_description: "Bad Request" });
  });

  it("refuses a code issued to another client", async () => {
    const fake = await setup();
    const q = await authorize(fake);
    const res = await exchange(fake, q.get("code")!, { client_id: DESKTOP.clientId, client_secret: DESKTOP.clientSecret });
    expect(res.status).toBe(400);
    expect((await oauthError(res)).error).toBe("invalid_grant");
  });

  it.each([
    ["an unknown client", { client_id: "nope" }, 401, { error: "invalid_client", error_description: "The OAuth client was not found." }],
    ["a wrong secret", { client_secret: "wrong" }, 401, { error: "invalid_client", error_description: "Unauthorized" }],
    ["a missing secret", { client_secret: "" }, 400, { error: "invalid_request", error_description: "client_secret is missing." }],
    ["a missing client id", { client_id: "" }, 400, { error: "invalid_request", error_description: "Could not determine client ID from request." }],
    ["a missing code", { code: "" }, 400, { error: "invalid_request", error_description: "Missing required parameter: code" }],
    ["a missing redirect_uri", { redirect_uri: "" }, 400, { error: "invalid_request", error_description: "Missing parameter: redirect_uri" }],
    ["an unknown grant type", { grant_type: "magic" }, 400, { error: "unsupported_grant_type", error_description: "Invalid grant_type: magic" }],
    // Google's OAuth clients have no client-credentials grant (service accounts use jwt-bearer).
    ["client_credentials", { grant_type: "client_credentials" }, 400, { error: "unsupported_grant_type", error_description: "Invalid grant_type: client_credentials" }],
  ])("refuses %s", async (_what, override, status, body) => {
    const fake = await setup();
    const q = await authorize(fake);
    const fields: Record<string, string> = {
      grant_type: "authorization_code",
      code: q.get("code")!,
      client_id: WEB.clientId,
      client_secret: WEB.clientSecret,
      redirect_uri: WEB.redirect,
      ...override,
    };
    for (const k of Object.keys(fields)) if (fields[k] === "") delete fields[k];
    const res = await fake.fetch(TOKEN, form(fields));
    expect(res.status).toBe(status);
    expect(await res.json()).toEqual(body);
  });

  it("accepts client credentials in HTTP Basic", async () => {
    const fake = await setup();
    const q = await authorize(fake);
    const basic = Buffer.from(`${WEB.clientId}:${WEB.clientSecret}`).toString("base64");
    const res = await fake.fetch(
      TOKEN,
      form({ grant_type: "authorization_code", code: q.get("code")!, redirect_uri: WEB.redirect }, { authorization: `Basic ${basic}` }),
    );
    expect(res.status).toBe(200);
  });

  it("answers 501 for a grant type it does not model, an unknown field, or a non-form body", async () => {
    const fake = await setup();
    const jwt = await fake.fetch(TOKEN, form({ grant_type: "urn:ietf:params:oauth:grant-type:jwt-bearer", assertion: "x" }));
    expect(jwt.status).toBe(501);
    const q = await authorize(fake);
    expect((await exchange(fake, q.get("code")!, { audience: "x" })).status).toBe(501);
    const json = await fake.fetch(TOKEN, { method: "POST", headers: { "content-type": "application/json" }, body: "{}" });
    expect(json.status).toBe(501);
  });
});

describe("POST oauth2.googleapis.com/token, refresh_token", () => {
  function refresh(fake: Awaited<ReturnType<typeof setup>>, token: string, extra: Record<string, string> = {}) {
    return fake.fetch(
      TOKEN,
      form({ grant_type: "refresh_token", refresh_token: token, client_id: WEB.clientId, client_secret: WEB.clientSecret, ...extra }),
    );
  }

  it("mints a new access token with the grant's scopes and no new refresh token", async () => {
    const fake = await setup();
    const first = await signIn(fake);
    await control(fake, "POST", "/__fake/clock", { advanceMs: 5000 });
    const res = await refresh(fake, first.refresh_token!);
    expect(res.status).toBe(200);
    const t = (await res.json()) as TokenBody;
    expect(Object.keys(t).sort()).toEqual(["access_token", "expires_in", "id_token", "scope", "token_type"]);
    expect(t.access_token).not.toBe(first.access_token);
    expect(t.scope).toBe(first.scope);
    const claims = decodeJwt(t.id_token!).claims;
    expect(claims.nonce).toBeUndefined();
    expect(claims.iat).toBe(Math.floor(fake.clock.now() / 1000));
  });

  it("refuses an unknown refresh token", async () => {
    const fake = await setup();
    const res = await refresh(fake, "1//0nope");
    expect(res.status).toBe(400);
    expect(await oauthError(res)).toEqual({ error: "invalid_grant", error_description: "Token has been expired or revoked." });
  });

  it("refuses a refresh token issued to another client", async () => {
    const fake = await setup();
    const first = await signIn(fake);
    const res = await refresh(fake, first.refresh_token!, { client_id: DESKTOP.clientId, client_secret: DESKTOP.clientSecret });
    expect(res.status).toBe(400);
    expect(await oauthError(res)).toEqual({ error: "unauthorized_client", error_description: "Unauthorized" });
  });

  it("refuses a missing refresh token", async () => {
    const fake = await setup();
    const res = await fake.fetch(TOKEN, form({ grant_type: "refresh_token", client_id: WEB.clientId, client_secret: WEB.clientSecret }));
    expect(await oauthError(res)).toEqual({ error: "invalid_request", error_description: "Missing required parameter: refresh_token" });
  });
});
