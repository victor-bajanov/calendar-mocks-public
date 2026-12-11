import { describe, expect, it } from "vitest";
import { createFake } from "../../../src/index.ts";
import { CONSUMER_TENANT_ID, entra } from "../../../src/microsoft/entra/index.ts";
import {
  authorize,
  BASE_SEED,
  CLIENT,
  codeFor,
  control,
  decodeJwt,
  exchange,
  GRAPH,
  LOGIN,
  makeFake,
  PINNED,
  pkce,
  REAL,
  REDIRECT,
  SECRET,
  signIn,
  TENANT_A,
  TENANT_B,
  token,
} from "./helpers.ts";

const CLIENT_2 = "00000000-0000-0000-0000-0000000000c2";
const PUBLIC_CLIENT = "00000000-0000-0000-0000-0000000000c3";
const TWO_APPS = {
  ...BASE_SEED,
  entra: {
    applications: [
      { clientId: CLIENT, clientSecret: SECRET, redirectUris: [REDIRECT] },
      { clientId: CLIENT_2, clientSecret: "other-secret", redirectUris: [REDIRECT] },
      { clientId: PUBLIC_CLIENT, redirectUris: [REDIRECT] },
    ],
  },
};

function aadsts(body: any, code: number) {
  expect(body.error_codes).toEqual([code]);
  expect(body.error_description).toMatch(new RegExp(`^AADSTS${code}: .*Trace ID: [0-9a-f-]{36} Correlation ID: [0-9a-f-]{36} Timestamp: \\d{4}-\\d\\d-\\d\\d \\d\\d:\\d\\d:\\d\\dZ$`, "s"));
  expect(body.timestamp).toMatch(/^\d{4}-\d\d-\d\d \d\d:\d\d:\d\dZ$/);
  expect(body.trace_id).toMatch(/^[0-9a-f-]{36}$/);
  expect(body.correlation_id).toMatch(/^[0-9a-f-]{36}$/);
  expect(body.error_uri).toBe(`https://login.microsoftonline.com/error?code=${code}`);
}

describe("token: authorization_code", () => {
  it("returns the v2.0 token response", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    const res = await exchange(fake, code);
    expect(res.status).toBe(200);
    expect(res.headers.get("cache-control")).toBe("no-store, no-cache");
    expect(res.headers.get("pragma")).toBe("no-cache");
    expect(Object.keys(res.body).sort()).toEqual(
      ["access_token", "expires_in", "ext_expires_in", "id_token", "refresh_token", "scope", "token_type"].sort(),
    );
    expect(res.body).toMatchObject({
      token_type: "Bearer",
      expires_in: 3599,
      ext_expires_in: 3599,
      scope: `${GRAPH}Calendars.ReadWrite ${GRAPH}Mail.Send`,
    });
    expect(res.body.refresh_token).toMatch(/^[\w.-]{40,}$/);
  });

  it("issues an id_token with the claims of the v2.0 endpoint", async () => {
    const fake = await makeFake();
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const body = await signIn(fake, "alice@contoso.test", { nonce: "n-0S6_WzA2Mj" });
    const { header, payload, signature } = decodeJwt(body.id_token!);
    expect(header).toMatchObject({ typ: "JWT", alg: "RS256", kid: expect.any(String) });
    expect(signature).toMatch(/^[A-Za-z0-9_-]{342}$/);
    const iat = PINNED / 1000;
    expect(payload).toEqual({
      aud: CLIENT,
      iss: `https://login.microsoftonline.com/${TENANT_A}/v2.0`,
      iat,
      nbf: iat,
      exp: iat + 3600,
      name: "Alice Example",
      preferred_username: "alice@contoso.test",
      email: "alice@contoso.test",
      xms_edov: true,
      nonce: "n-0S6_WzA2Mj",
      oid: alice.subject,
      sub: expect.stringMatching(/^[A-Za-z0-9_-]{43}$/),
      tid: TENANT_A,
      ver: "2.0",
    });
    expect(alice.subject).toMatch(/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-[89ab][0-9a-f]{3}-[0-9a-f]{12}$/);
  });

  it("keeps sub stable per account and app, and different across apps", async () => {
    const fake = await makeFake(TWO_APPS);
    const sub1 = decodeJwt((await signIn(fake, "alice@contoso.test")).id_token!).payload.sub;
    const sub2 = decodeJwt((await signIn(fake, "alice@contoso.test")).id_token!).payload.sub;
    const code = await codeFor(fake, "alice@contoso.test", { client_id: CLIENT_2 });
    const other = await exchange(fake, code, { client_id: CLIENT_2, client_secret: "other-secret" });
    expect(sub1).toBe(sub2);
    expect(decodeJwt(other.body.id_token).payload.sub).not.toBe(sub1);
  });

  it("issues a personal account's id_token from the consumer tenant, without xms_edov", async () => {
    const fake = await makeFake();
    const carol = fake.store.directory.findAccount("microsoft", "carol@outlook.test")!;
    const { payload } = decodeJwt((await signIn(fake, "carol@outlook.test")).id_token!);
    expect(payload).toMatchObject({
      tid: CONSUMER_TENANT_ID,
      iss: `https://login.microsoftonline.com/${CONSUMER_TENANT_ID}/v2.0`,
      preferred_username: "carol@outlook.test",
      email: "carol@outlook.test",
      oid: carol.subject,
    });
    expect(payload).not.toHaveProperty("xms_edov");
    expect(carol.subject).toMatch(/^00000000-0000-0000-[0-9a-f]{4}-[0-9a-f]{12}$/);
  });

  it("puts email and xms_edov in the id_token per the account's policy", async () => {
    const fake = await makeFake({
      ...BASE_SEED,
      accounts: [
        { provider: "microsoft", address: "nomail@contoso.test", tenant: TENANT_A, attributes: { mail: null } },
        { provider: "microsoft", address: "spoof@fabrikam.test", tenant: TENANT_B, attributes: { mail: "victim@contoso.test", xmsEdov: false } },
        { provider: "microsoft", address: "quiet@contoso.test", tenant: TENANT_A, attributes: { xmsEdov: null } },
        { provider: "microsoft", address: "msa@outlook.test", attributes: { msa: true, xmsEdov: true } },
      ],
    });
    const claims = async (who: string) => decodeJwt((await signIn(fake, who)).id_token!).payload;
    const nomail = await claims("nomail@contoso.test");
    expect(nomail).not.toHaveProperty("email");
    expect(nomail.preferred_username).toBe("nomail@contoso.test");
    expect(await claims("spoof@fabrikam.test")).toMatchObject({ email: "victim@contoso.test", xms_edov: false, preferred_username: "spoof@fabrikam.test" });
    const quiet = await claims("quiet@contoso.test");
    expect(quiet.email).toBe("quiet@contoso.test");
    expect(quiet).not.toHaveProperty("xms_edov");
    expect(await claims("msa@outlook.test")).toMatchObject({ xms_edov: true });
  });

  it("issues claims, id_token and refresh token only for the scopes asked for", async () => {
    const fake = await makeFake();
    const bare = await signIn(fake, "alice@contoso.test", { scope: `${GRAPH}Calendars.ReadWrite` });
    expect(bare).not.toHaveProperty("id_token");
    expect(bare).not.toHaveProperty("refresh_token");
    const openidOnly = decodeJwt((await signIn(fake, "alice@contoso.test", { scope: "openid" })).id_token!).payload;
    for (const claim of ["email", "xms_edov", "name", "preferred_username", "nonce"]) expect(openidOnly).not.toHaveProperty(claim);
    expect(openidOnly).toMatchObject({ oid: expect.any(String), tid: TENANT_A });
  });

  it("stamps tokens with the fake's clock", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    fake.clock.advance(5 * 60_000);
    const res = await exchange(fake, code);
    expect(decodeJwt(res.body.id_token).payload.iat).toBe(PINNED / 1000 + 300);
    expect(decodeJwt(res.body.access_token).payload.exp).toBe(PINNED / 1000 + 300 + 3599);
  });

  it("issues a Graph access token naming the account, tenant, app and scopes", async () => {
    const fake = await makeFake();
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const body = await signIn(fake, "alice@contoso.test");
    const { header, payload } = decodeJwt(body.access_token);
    expect(header).toMatchObject({ typ: "JWT", alg: "RS256" });
    expect(payload).toMatchObject({
      aud: "00000003-0000-0000-c000-000000000000",
      iss: `https://sts.windows.net/${TENANT_A}/`,
      appid: CLIENT,
      oid: alice.subject,
      tid: TENANT_A,
      upn: "alice@contoso.test",
      scp: "Calendars.ReadWrite Mail.Send openid profile email",
      ver: "1.0",
    });
  });

  it("redeems a code once (AADSTS54005)", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    expect((await exchange(fake, code)).status).toBe(200);
    const again = await exchange(fake, code);
    expect(again.status).toBe(400);
    expect(again.body.error).toBe("invalid_grant");
    aadsts(again.body, 54005);
  });

  it("expires a code after ten minutes (AADSTS70008)", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    fake.clock.advance(10 * 60_000 + 1000);
    const res = await exchange(fake, code);
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 70008);
  });

  it("refuses a code it never issued (AADSTS9002313)", async () => {
    const fake = await makeFake();
    const res = await exchange(fake, "not-a-code");
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 9002313);
  });

  it("needs the code's redirect_uri back", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    const missing = await exchange(fake, code, { redirect_uri: undefined });
    expect(missing).toMatchObject({ status: 400, body: { error: "invalid_request" } });
    aadsts(missing.body, 900144);
    const other = await exchange(fake, code, { redirect_uri: "http://127.0.0.1:9101/oauth/callback" });
    expect(other).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(other.body, 500112);
    expect((await exchange(fake, code)).status).toBe(200);
  });

  it("refuses a code issued to another client", async () => {
    const fake = await makeFake(TWO_APPS);
    const code = await codeFor(fake, "alice@contoso.test");
    const res = await exchange(fake, code, { client_id: CLIENT_2, client_secret: "other-secret" });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 70000);
  });

  it("redeems a PKCE code once under concurrent redemptions", async () => {
    const fake = await makeFake();
    const { verifier, challenge } = pkce();
    const code = await codeFor(fake, "alice@contoso.test", { code_challenge: challenge, code_challenge_method: "S256" });
    const results = await Promise.all([exchange(fake, code, { code_verifier: verifier }), exchange(fake, code, { code_verifier: verifier })]);
    expect(results.map((r) => r.status).sort()).toEqual([200, 400]);
    aadsts(results.find((r) => r.status === 400)!.body, 54005);
  });

  it("checks PKCE (S256 and plain)", async () => {
    const fake = await makeFake();
    const { verifier, challenge } = pkce();
    const code = await codeFor(fake, "alice@contoso.test", { code_challenge: challenge, code_challenge_method: "S256" });
    for (const bad of [undefined, `${verifier}x`]) {
      const res = await exchange(fake, code, { code_verifier: bad });
      expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
      aadsts(res.body, 501481);
    }
    expect((await exchange(fake, code, { code_verifier: verifier })).status).toBe(200);

    const plain = await codeFor(fake, "alice@contoso.test", { code_challenge: verifier });
    expect((await exchange(fake, plain, { code_verifier: verifier })).status).toBe(200);
  });

  it("checks the token endpoint's tenant against the account", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    const res = await exchange(fake, code, {}, TENANT_B);
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 50020);
    const unknown = await exchange(fake, code, {}, "00000000-0000-0000-0000-0000000000ee");
    expect(unknown).toMatchObject({ status: 400, body: { error: "invalid_request" } });
    aadsts(unknown.body, 90002);
  });

  it("accepts a scope parameter within the grant and refuses one beyond it", async () => {
    const fake = await makeFake();
    const within = await exchange(fake, await codeFor(fake, "alice@contoso.test"), { scope: `${GRAPH}Mail.Send openid` });
    expect(within.status).toBe(200);
    const beyond = await exchange(fake, await codeFor(fake, "alice@contoso.test"), { scope: `${GRAPH}Mail.Read` });
    expect(beyond).toMatchObject({ status: 400, body: { error: "invalid_grant", suberror: "consent_required" } });
    aadsts(beyond.body, 65001);
  });
});

describe("token: client authentication", () => {
  it("refuses a wrong secret (AADSTS7000215) and a missing one (AADSTS7000218) with 401", async () => {
    const fake = await makeFake();
    const wrong = await exchange(fake, await codeFor(fake, "alice@contoso.test"), { client_secret: "nope" });
    expect(wrong).toMatchObject({ status: 401, body: { error: "invalid_client" } });
    aadsts(wrong.body, 7000215);
    const missing = await exchange(fake, await codeFor(fake, "alice@contoso.test"), { client_secret: undefined });
    expect(missing).toMatchObject({ status: 401, body: { error: "invalid_client" } });
    aadsts(missing.body, 7000218);
  });

  it("doesn't spend the code on a failed client authentication (redeem again with the secret)", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    expect((await exchange(fake, code, { client_secret: undefined })).body.error_codes).toEqual([7000218]);
    expect((await exchange(fake, code)).status).toBe(200);
  });

  it("accepts client_secret_basic", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    const basic = Buffer.from(`${encodeURIComponent(CLIENT)}:${encodeURIComponent(SECRET)}`).toString("base64");
    const res = await token(
      fake,
      { grant_type: "authorization_code", code, redirect_uri: REDIRECT },
      "common",
      { authorization: `Basic ${basic}` },
    );
    expect(res.status).toBe(200);
  });

  it("refuses an unknown client (AADSTS700016) and a missing client_id (AADSTS900144)", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test");
    const unknown = await exchange(fake, code, { client_id: "00000000-0000-0000-0000-0000000000ff" });
    expect(unknown).toMatchObject({ status: 400, body: { error: "unauthorized_client" } });
    aadsts(unknown.body, 700016);
    const missing = await exchange(fake, code, { client_id: undefined });
    expect(missing).toMatchObject({ status: 400, body: { error: "invalid_request" } });
    aadsts(missing.body, 900144);
  });

  it("takes no secret from a public client (AADSTS700025)", async () => {
    const fake = await makeFake(TWO_APPS);
    const { verifier, challenge } = pkce();
    const code = await codeFor(fake, "alice@contoso.test", { client_id: PUBLIC_CLIENT, code_challenge: challenge, code_challenge_method: "S256" });
    const withSecret = await exchange(fake, code, { client_id: PUBLIC_CLIENT, client_secret: "anything", code_verifier: verifier });
    expect(withSecret).toMatchObject({ status: 401, body: { error: "invalid_client" } });
    aadsts(withSecret.body, 700025);
    const res = await exchange(fake, code, { client_id: PUBLIC_CLIENT, client_secret: undefined, code_verifier: verifier });
    expect(res.status).toBe(200);
  });
});

describe("token: request validation", () => {
  it("needs grant_type (AADSTS900144)", async () => {
    const fake = await makeFake();
    const res = await token(fake, { client_id: CLIENT, client_secret: SECRET, code: "x" });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_request" } });
    aadsts(res.body, 900144);
  });

  it("refuses a grant_type that isn't one (AADSTS70003)", async () => {
    const fake = await makeFake();
    const res = await token(fake, { grant_type: "magic", client_id: CLIENT, client_secret: SECRET });
    expect(res).toMatchObject({ status: 400, body: { error: "unsupported_grant_type" } });
    aadsts(res.body, 70003);
  });

  it("refuses a body that isn't a form (AADSTS900144)", async () => {
    const fake = await makeFake();
    const res = await fake.handle(
      new Request(`${LOGIN}/common/oauth2/v2.0/token`, {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ grant_type: "refresh_token" }),
      }),
    );
    expect(res.status).toBe(400);
    aadsts(await res.json(), 900144);
  });

  it.each([
    ["client_credentials", { grant_type: "client_credentials", client_id: CLIENT, client_secret: SECRET, scope: `${GRAPH}.default` }],
    ["device code", { grant_type: "urn:ietf:params:oauth:grant-type:device_code", client_id: CLIENT, device_code: "x" }],
    ["an unmodelled body field", { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: "x", client_info: "1" }],
  ])("is a 501 for %s", async (_what, form) => {
    const fake = await makeFake();
    const res = await token(fake, form);
    expect(res).toMatchObject({ status: 501, body: { error: "fake_unimplemented" } });
  });

  it("is a 501 for a query parameter on the token endpoint", async () => {
    const fake = await makeFake();
    const res = await fake.handle(new Request(`${LOGIN}/common/oauth2/v2.0/token?p=1`, { method: "POST" }));
    expect(res.status).toBe(501);
  });
});

describe("token: refresh_token (rotating)", () => {
  it("rotates: a new refresh token each time, and the old one keeps working until it expires", async () => {
    const fake = await makeFake();
    const first = await signIn(fake, "alice@contoso.test");
    const refresh = (rt: string) => token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: rt });
    const r1 = await refresh(first.refresh_token!);
    expect(r1.status).toBe(200);
    expect(r1.body).toMatchObject({ token_type: "Bearer", expires_in: 3599, scope: `${GRAPH}Calendars.ReadWrite ${GRAPH}Mail.Send` });
    expect(r1.body.refresh_token).not.toBe(first.refresh_token);
    expect(r1.body.access_token).not.toBe(first.access_token);
    expect(decodeJwt(r1.body.id_token).payload).toMatchObject({ aud: CLIENT, tid: TENANT_A, preferred_username: "alice@contoso.test" });
    expect(decodeJwt(r1.body.id_token).payload).not.toHaveProperty("nonce");

    // Live Entra doesn't revoke a refresh token on use: concurrent refreshes both succeed.
    const reused = await refresh(first.refresh_token!);
    expect(reused.status).toBe(200);
    expect(reused.body.refresh_token).not.toBe(r1.body.refresh_token);

    const r2 = await refresh(r1.body.refresh_token);
    expect(r2.status).toBe(200);
  });

  it("serves two concurrent refreshes with the same token", async () => {
    const fake = await makeFake();
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    const form = { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: refresh_token! };
    const [a, b] = await Promise.all([token(fake, form), token(fake, form)]);
    expect([a.status, b.status]).toEqual([200, 200]);
    expect(a.body.refresh_token).not.toBe(b.body.refresh_token);
  });

  it("refuses every refresh token of a grant revoked through the control plane (AADSTS50173)", async () => {
    const fake = await makeFake(TWO_APPS);
    const first = await signIn(fake, "alice@contoso.test");
    const refresh = (rt: string, client = CLIENT, secret = SECRET) =>
      token(fake, { grant_type: "refresh_token", client_id: client, client_secret: secret, refresh_token: rt });
    const rotated = (await refresh(first.refresh_token!)).body.refresh_token;
    const code = await codeFor(fake, "alice@contoso.test", { client_id: CLIENT_2 });
    const other = (await exchange(fake, code, { client_id: CLIENT_2, client_secret: "other-secret" })).body.refresh_token;
    const bob = (await signIn(fake, "bob@fabrikam.test")).refresh_token!;

    const res = await control(fake, "POST", "/entra/revoke", { address: "alice@contoso.test", clientId: CLIENT });
    expect(res).toMatchObject({ status: 200, body: { revoked: 2 } });
    for (const rt of [first.refresh_token!, rotated]) {
      const r = await refresh(rt);
      expect(r).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
      aadsts(r.body, 50173);
    }
    expect((await refresh(other, CLIENT_2, "other-secret")).status).toBe(200);
    expect((await refresh(bob)).status).toBe(200);
    // Consent goes with the grant: a silent sign-in now needs consent again.
    const silent = await authorize(fake, { prompt: "none", login_hint: "alice@contoso.test" });
    expect(new URL(silent.headers.get("location")!).searchParams.get("error")).toBe("consent_required");
    // A fresh sign-in works again.
    expect((await refresh((await signIn(fake, "alice@contoso.test")).refresh_token!)).status).toBe(200);
  });

  it("voids the account's unredeemed codes too: a code issued before the revoke answers AADSTS50173", async () => {
    const fake = await makeFake(TWO_APPS);
    const before = await codeFor(fake, "alice@contoso.test");
    const otherApp = await codeFor(fake, "alice@contoso.test", { client_id: CLIENT_2 });
    const bob = await codeFor(fake, "bob@fabrikam.test");
    expect(await control(fake, "POST", "/entra/revoke", { address: "alice@contoso.test", clientId: CLIENT })).toMatchObject({ status: 200 });
    const res = await exchange(fake, before);
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 50173);
    // Another app's code, and another account's, are untouched.
    expect((await exchange(fake, otherApp, { client_id: CLIENT_2, client_secret: "other-secret" })).status).toBe(200);
    expect((await exchange(fake, bob)).status).toBe(200);
    // A code issued after the revoke redeems.
    expect((await exchange(fake, await codeFor(fake, "alice@contoso.test"))).status).toBe(200);
  });

  it("revokes an account's grants for every app without clientId", async () => {
    const fake = await makeFake(TWO_APPS);
    const mine = (await signIn(fake, "alice@contoso.test")).refresh_token!;
    const code = await codeFor(fake, "alice@contoso.test", { client_id: CLIENT_2 });
    const other = (await exchange(fake, code, { client_id: CLIENT_2, client_secret: "other-secret" })).body.refresh_token;
    expect(await control(fake, "POST", "/entra/revoke", { address: "alice@contoso.test" })).toMatchObject({ status: 200, body: { revoked: 2 } });
    expect((await token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: mine })).status).toBe(400);
    expect((await token(fake, { grant_type: "refresh_token", client_id: CLIENT_2, client_secret: "other-secret", refresh_token: other })).status).toBe(400);
  });

  it.each([
    [{ address: "ghost@contoso.test" }, "unknown_account"],
    [{ address: "alice@contoso.test", clientId: "nope" }, "unknown_client"],
    [{ address: "alice@contoso.test", colour: "red" }, "invalid_revoke"],
    [{}, "invalid_revoke"],
  ])("refuses the revoke call %j with 400 %s", async (body, error) => {
    const fake = await makeFake();
    expect(await control(fake, "POST", "/entra/revoke", body)).toMatchObject({ status: 400, body: { error } });
  });

  it("refuses an unknown refresh token (AADSTS9002313)", async () => {
    const fake = await makeFake();
    const res = await token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: "nope" });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 9002313);
  });

  it("expires a refresh token 90 days after it was issued (AADSTS700082)", async () => {
    const fake = await makeFake();
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    fake.clock.advance(90 * 86_400_000 + 1000);
    const res = await token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: refresh_token! });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 700082);
  });

  it("refuses a refresh token presented by another client", async () => {
    const fake = await makeFake(TWO_APPS);
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    const res = await token(fake, { grant_type: "refresh_token", client_id: CLIENT_2, client_secret: "other-secret", refresh_token: refresh_token! });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_grant" } });
    aadsts(res.body, 70000);
  });

  it("narrows to a scope parameter within the grant and refuses one beyond it (AADSTS65001)", async () => {
    const fake = await makeFake();
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    const narrow = await token(fake, {
      grant_type: "refresh_token",
      client_id: CLIENT,
      client_secret: SECRET,
      refresh_token: refresh_token!,
      scope: `${GRAPH}Calendars.ReadWrite offline_access`,
    });
    expect(narrow).toMatchObject({ status: 200, body: { scope: `${GRAPH}Calendars.ReadWrite` } });
    expect(narrow.body).not.toHaveProperty("id_token");
    const wide = await token(fake, {
      grant_type: "refresh_token",
      client_id: CLIENT,
      client_secret: SECRET,
      refresh_token: narrow.body.refresh_token,
      scope: `${GRAPH}Mail.Read`,
    });
    expect(wide).toMatchObject({ status: 400, body: { error: "invalid_grant", suberror: "consent_required" } });
    aadsts(wide.body, 65001);
  });

  it("follows a renamed account (identity is the oid)", async () => {
    const fake = await makeFake();
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    fake.store.directory.renameAccount("microsoft:alice@contoso.test", "alice.renamed@contoso.test");
    const res = await token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: refresh_token! });
    expect(decodeJwt(res.body.id_token).payload.preferred_username).toBe("alice.renamed@contoso.test");
  });

  it("survives a store dump and load (snapshots)", async () => {
    const fake = await makeFake();
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    const dump = fake.store.dump();
    const other = createFake({ seed: "elsewhere", clock: { realNow: () => REAL, startAt: PINNED }, modules: [entra] });
    other.store.load(dump);
    const res = await token(other, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: refresh_token! });
    expect(res.status).toBe(200);
  });

  it("forgets every grant on reset", async () => {
    const fake = await makeFake();
    const { refresh_token } = await signIn(fake, "alice@contoso.test");
    await control(fake, "POST", "/reset", {});
    await control(fake, "POST", "/seed", BASE_SEED);
    const res = await token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: refresh_token! });
    expect(res.status).toBe(400);
  });
});

describe("the entra seed section", () => {
  it("returns the registered applications", async () => {
    const fake = createFake({ seed: "x", modules: [entra] });
    const res = await control(fake, "POST", "/seed", BASE_SEED);
    expect(res.body.sections.entra).toEqual({ applications: [CLIENT] });
  });

  it.each([
    ["an unknown field", { applications: [{ clientId: "c", redirectUris: [REDIRECT], colour: "red" }] }],
    ["an unknown section key", { apps: [] }],
    ["no redirect URIs", { applications: [{ clientId: "c", redirectUris: [] }] }],
    ["a relative redirect URI", { applications: [{ clientId: "c", redirectUris: ["/cb"] }] }],
    ["a duplicate client id", { applications: [{ clientId: "c", redirectUris: [REDIRECT] }, { clientId: "c", redirectUris: [REDIRECT] }] }],
    ["an unknown signInAudience", { applications: [{ clientId: "c", redirectUris: [REDIRECT], signInAudience: "Everyone" }] }],
    ["a non-string secret", { applications: [{ clientId: "c", redirectUris: [REDIRECT], clientSecret: 5 }] }],
  ])("refuses %s, keeping the store as it was", async (_what, section) => {
    const fake = createFake({ seed: "x", modules: [entra] });
    const res = await control(fake, "POST", "/seed", { entra: section });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_seed" } });
    expect((await control(fake, "GET", "/state")).body.store.slots["entra.state"].applications).toEqual({});
  });

  it("refuses a client id already registered by an earlier seed", async () => {
    const fake = await makeFake();
    const res = await control(fake, "POST", "/seed", { entra: { applications: [{ clientId: CLIENT, redirectUris: [REDIRECT] }] } });
    expect(res).toMatchObject({ status: 400, body: { error: "invalid_seed" } });
  });
});
