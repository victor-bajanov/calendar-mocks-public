import { describe, expect, it } from "vitest";
import { createFake } from "../../../src/index.ts";
import { CONSUMER_TENANT_ID, createEntraModule, entra } from "../../../src/microsoft/entra/index.ts";
import {
  authorize,
  BASE_SEED,
  CLIENT,
  codeFor,
  control,
  decodeJwt,
  exchange,
  GRAPH,
  makeFake,
  PINNED,
  REAL,
  redirected,
  REDIRECT,
  SECRET,
  signIn,
  TENANT_A,
} from "./helpers.ts";

async function page(res: Response) {
  return { status: res.status, type: res.headers.get("content-type") ?? "", location: res.headers.get("location"), text: await res.text() };
}

describe("authorize: headless sign-in", () => {
  it("auto-approves the login_hint account with a 302 carrying code, state and session_state", async () => {
    const fake = await makeFake();
    const res = await authorize(fake, { login_hint: "alice@contoso.test" });
    const { base, params, fragment } = redirected(res);
    expect(base).toBe(REDIRECT);
    expect(fragment).toBe(false);
    expect(params.get("code")).toMatch(/^[\w.-]{20,}$/);
    expect(params.get("state")).toBe("st-1");
    expect(params.get("session_state")).toMatch(/^[0-9a-f-]{36}$/);
  });

  it("signs in as the control plane's next sign-in when there's no login_hint, once", async () => {
    const fake = await makeFake();
    expect((await control(fake, "PUT", "/next-sign-in", { address: "bob@fabrikam.test" })).status).toBe(200);
    const body = await signIn(fake, undefined);
    expect(decodeJwt(body.id_token!).payload.preferred_username).toBe("bob@fabrikam.test");
    const again = await page(await authorize(fake, {}));
    expect(again.status).toBe(501);
    expect(JSON.parse(again.text)).toMatchObject({ error: "fake_unimplemented", kind: "behaviour" });
    expect(JSON.parse(again.text).what).toMatch(/interactive sign-in/);
  });

  it("prefers login_hint and leaves the next sign-in pending", async () => {
    const fake = await makeFake();
    await control(fake, "PUT", "/next-sign-in", { address: "bob@fabrikam.test" });
    const body = await signIn(fake, "alice@contoso.test");
    expect(decodeJwt(body.id_token!).payload.preferred_username).toBe("alice@contoso.test");
    expect((await control(fake, "GET", "/next-sign-in")).body.nextSignIn.address).toBe("bob@fabrikam.test");
  });

  it("doesn't consume another provider's next sign-in", async () => {
    const fake = await makeFake({ ...BASE_SEED, accounts: [...BASE_SEED.accounts, { provider: "google", address: "g@example.test" }] });
    await control(fake, "PUT", "/next-sign-in", { address: "g@example.test" });
    expect((await authorize(fake, {})).status).toBe(501);
    expect((await control(fake, "GET", "/next-sign-in")).body.nextSignIn.key).toBe("google:g@example.test");
  });

  it("matches login_hint case-insensitively and through aliases", async () => {
    const fake = await makeFake({
      ...BASE_SEED,
      accounts: [{ provider: "microsoft", address: "dan@contoso.test", tenant: TENANT_A, aliases: ["daniel@contoso.test"] }],
    });
    const body = await signIn(fake, "DANIEL@contoso.test");
    expect(decodeJwt(body.id_token!).payload.preferred_username).toBe("dan@contoso.test");
  });

  it("shows AADSTS50034 for a login_hint no account answers to", async () => {
    const fake = await makeFake();
    const res = await page(await authorize(fake, { login_hint: "ghost@contoso.test" }));
    expect(res.status).toBe(400);
    expect(res.location).toBeNull();
    expect(res.type).toMatch(/text\/html/);
    expect(res.text).toMatch(/AADSTS50034/);
  });

  it("refuses a Microsoft account with neither a tenant nor msa:true as a fake misconfiguration", async () => {
    const fake = await makeFake({ ...BASE_SEED, accounts: [{ provider: "microsoft", address: "orphan@contoso.test" }] });
    const res = await page(await authorize(fake, { login_hint: "orphan@contoso.test" }));
    expect(res.status).toBe(500);
    expect(res.text).toMatch(/no tenant/);
  });
});

describe("authorize: client and redirect validation (shown on Entra's page, never redirected)", () => {
  it("refuses an unknown client_id with AADSTS700016", async () => {
    const fake = await makeFake();
    const res = await page(await authorize(fake, { login_hint: "alice@contoso.test", client_id: "00000000-0000-0000-0000-0000000000ff" }));
    expect(res).toMatchObject({ status: 400, location: null });
    expect(res.text).toMatch(/AADSTS700016/);
  });

  it("refuses a missing client_id with AADSTS900144", async () => {
    const fake = await makeFake();
    const res = await page(await authorize(fake, { login_hint: "alice@contoso.test", client_id: undefined }));
    expect(res).toMatchObject({ status: 400, location: null });
    expect(res.text).toMatch(/AADSTS900144.*client_id/);
  });

  it("refuses an unregistered redirect_uri with AADSTS50011", async () => {
    const fake = await makeFake();
    for (const uri of ["http://127.0.0.1:9100/elsewhere", "https://evil.test/oauth/callback", "http://127.0.0.1:9100/oauth/callback?x=1"]) {
      const res = await page(await authorize(fake, { login_hint: "alice@contoso.test", redirect_uri: uri }));
      expect(res, uri).toMatchObject({ status: 400, location: null });
      expect(res.text).toMatch(/AADSTS50011/);
    }
  });

  it("ignores the port of a loopback redirect_uri, as Entra does", async () => {
    const fake = await makeFake();
    const res = await authorize(fake, { login_hint: "alice@contoso.test", redirect_uri: "http://127.0.0.1:5555/oauth/callback" });
    expect(redirected(res).base).toBe("http://127.0.0.1:5555/oauth/callback");
  });

  it("uses the first registered redirect URI when the request names none", async () => {
    const fake = await makeFake();
    const res = await authorize(fake, { login_hint: "alice@contoso.test", redirect_uri: undefined });
    expect(redirected(res).base).toBe(REDIRECT);
  });
});

describe("authorize: protocol errors are redirected back with error and state", () => {
  async function errorOf(over: Record<string, string | undefined>, tenant?: string) {
    const fake = await makeFake();
    const { params } = redirected(await authorize(fake, { login_hint: "alice@contoso.test", ...over }, tenant));
    return { error: params.get("error"), description: params.get("error_description") ?? "", state: params.get("state"), code: params.get("code") };
  }

  it("needs response_type", async () => {
    expect(await errorOf({ response_type: undefined })).toMatchObject({ error: "invalid_request", state: "st-1", code: null });
    expect((await errorOf({ response_type: undefined })).description).toMatch(/^AADSTS900144: .*response_type/);
  });

  it("refuses a response_type that isn't one", async () => {
    expect(await errorOf({ response_type: "banana" })).toMatchObject({ error: "unsupported_response_type" });
  });

  it("needs scope", async () => {
    expect(await errorOf({ scope: undefined })).toMatchObject({ error: "invalid_request" });
    expect(await errorOf({ scope: "  " })).toMatchObject({ error: "invalid_request" });
  });

  it("refuses an unknown prompt value", async () => {
    expect(await errorOf({ prompt: "shout" })).toMatchObject({ error: "invalid_request" });
  });

  it("refuses an unknown response_mode", async () => {
    expect(await errorOf({ response_mode: "carrier_pigeon" })).toMatchObject({ error: "invalid_request" });
  });

  it("checks the PKCE parameters", async () => {
    expect(await errorOf({ code_challenge: "short", code_challenge_method: "S256" })).toMatchObject({ error: "invalid_request" });
    expect(await errorOf({ code_challenge: "x".repeat(43), code_challenge_method: "S512" })).toMatchObject({ error: "invalid_request" });
    expect(await errorOf({ code_challenge_method: "S256" })).toMatchObject({ error: "invalid_request" });
  });

  it("omits state from the redirect when the request had none", async () => {
    expect(await errorOf({ response_type: undefined, state: undefined })).toMatchObject({ error: "invalid_request", state: null });
  });
});

describe("authorize: what the fake doesn't model is a 501", () => {
  async function status(over: Record<string, string | undefined>, extraQuery = "") {
    const fake = await makeFake();
    const url = new URL(`https://login.microsoftonline.com/common/oauth2/v2.0/authorize${extraQuery}`);
    for (const [k, v] of Object.entries({
      client_id: CLIENT,
      redirect_uri: REDIRECT,
      response_type: "code",
      scope: "openid",
      login_hint: "alice@contoso.test",
      ...over,
    })) {
      if (v !== undefined) url.searchParams.set(k, v);
    }
    const res = await fake.handle(new Request(url));
    return { status: res.status, body: (await res.json().catch(() => null)) as any };
  }

  it.each([
    ["an implicit or hybrid response_type", { response_type: "code id_token" }],
    ["a non-Graph resource scope", { scope: "openid https://outlook.office.com/Calendars.Read" }],
    ["the .default scope", { scope: "https://graph.microsoft.com/.default" }],
    ["a Graph permission the fake doesn't know", { scope: "https://graph.microsoft.com/Sites.FullControl.All" }],
    ["prompt=create", { prompt: "create" }],
  ])("%s", async (_what, over) => {
    expect(await status(over)).toMatchObject({ status: 501, body: { error: "fake_unimplemented" } });
  });

  it("an undeclared query parameter", async () => {
    expect(await status({}, "?domain_hint=contoso.test")).toMatchObject({ status: 501, body: { kind: "query_parameter", parameter: "domain_hint" } });
  });

  it("accepts a Graph permission the module was told about", async () => {
    const fake = await makeFake(BASE_SEED, { modules: [createEntraModule({ graphPermissions: ["Sites.FullControl.All"] })] });
    const body = await signIn(fake, "alice@contoso.test", { scope: "openid https://graph.microsoft.com/sites.fullcontrol.all" });
    expect(body.scope).toBe(`${GRAPH}Sites.FullControl.All`);
  });

  it("a POST to authorize", async () => {
    const fake = await makeFake();
    const res = await fake.handle(new Request("https://login.microsoftonline.com/common/oauth2/v2.0/authorize", { method: "POST" }));
    expect(res.status).toBe(501);
  });
});

describe("authorize: response modes", () => {
  it("puts the code in the fragment for response_mode=fragment", async () => {
    const fake = await makeFake();
    const { params, fragment } = redirected(await authorize(fake, { login_hint: "alice@contoso.test", response_mode: "fragment" }));
    expect(fragment).toBe(true);
    expect(params.get("code")).toBeTruthy();
    expect(params.get("state")).toBe("st-1");
  });

  it("answers response_mode=form_post with an auto-submitting form", async () => {
    const fake = await makeFake();
    const res = await page(await authorize(fake, { login_hint: "alice@contoso.test", response_mode: "form_post", state: "a\"b<c" }));
    expect(res.status).toBe(200);
    expect(res.type).toMatch(/text\/html/);
    expect(res.text).toContain(`action="${REDIRECT}"`);
    expect(res.text).toMatch(/<input type="hidden" name="code" value="[\w.-]+"/);
    expect(res.text).toContain(`name="state" value="a&quot;b&lt;c"`);
  });
});

describe("authorize: prompt=none", () => {
  it("is login_required with nobody to sign in as", async () => {
    const fake = await makeFake();
    const { params } = redirected(await authorize(fake, { prompt: "none" }));
    expect(params.get("error")).toBe("login_required");
  });

  it("is login_required for a login_hint nobody answers to", async () => {
    const fake = await makeFake();
    const { params } = redirected(await authorize(fake, { prompt: "none", login_hint: "ghost@contoso.test" }));
    expect(params.get("error")).toBe("login_required");
  });

  it("is consent_required until the app's scopes are consented, then silent", async () => {
    const fake = await makeFake();
    const first = redirected(await authorize(fake, { prompt: "none", login_hint: "alice@contoso.test" })).params;
    expect(first.get("error")).toBe("consent_required");
    await signIn(fake, "alice@contoso.test");
    const second = redirected(await authorize(fake, { prompt: "none", login_hint: "alice@contoso.test" })).params;
    expect(second.get("error")).toBeNull();
    expect(second.get("code")).toBeTruthy();
  });
});

describe("authorize: tenants and audiences", () => {
  async function result(hint: string, tenant: string, seed: Record<string, unknown> = BASE_SEED) {
    const fake = await makeFake(seed);
    const res = await authorize(fake, { login_hint: hint }, tenant);
    if (res.status === 302) return { ok: true as const, code: redirected(res).params.get("code") };
    return { ok: false as const, status: res.status, text: await res.text() };
  }

  it.each([
    ["alice@contoso.test", "common"],
    ["carol@outlook.test", "common"],
    ["alice@contoso.test", "organizations"],
    ["carol@outlook.test", "consumers"],
    ["carol@outlook.test", CONSUMER_TENANT_ID],
    ["alice@contoso.test", TENANT_A],
    ["alice@contoso.test", TENANT_A.toUpperCase()],
    ["alice@contoso.test", "contoso.test"],
  ])("admits %s at /%s", async (hint, tenant) => {
    expect(await result(hint, tenant)).toMatchObject({ ok: true });
  });

  it.each([
    ["carol@outlook.test", "organizations", "AADSTS500200"],
    ["alice@contoso.test", "consumers", "AADSTS50020"],
    ["bob@fabrikam.test", TENANT_A, "AADSTS50020"],
    ["carol@outlook.test", TENANT_A, "AADSTS50020"],
  ])("refuses %s at /%s with %s", async (hint, tenant, code) => {
    const r = await result(hint, tenant);
    expect(r).toMatchObject({ ok: false, status: 400 });
    expect((r as { text: string }).text).toContain(code);
  });

  it("refuses a tenant it doesn't know with AADSTS90002", async () => {
    for (const tenant of ["00000000-0000-0000-0000-0000000000ee", "nowhere.test"]) {
      const r = await result("alice@contoso.test", tenant);
      expect(r, tenant).toMatchObject({ ok: false, status: 400 });
      expect((r as { text: string }).text).toContain("AADSTS90002");
    }
  });

  it("holds an app to its signInAudience", async () => {
    const msaOnly = {
      ...BASE_SEED,
      entra: { applications: [{ clientId: CLIENT, clientSecret: SECRET, redirectUris: [REDIRECT], signInAudience: "PersonalMicrosoftAccount" }] },
    };
    expect((await result("carol@outlook.test", "common", msaOnly)) as { text?: string }).toMatchObject({ ok: false, text: expect.stringContaining("AADSTS9002331") });
    expect(await result("carol@outlook.test", "consumers", msaOnly)).toMatchObject({ ok: true });

    const orgsOnly = {
      ...BASE_SEED,
      entra: { applications: [{ clientId: CLIENT, clientSecret: SECRET, redirectUris: [REDIRECT], signInAudience: "AzureADMultipleOrgs" }] },
    };
    expect(await result("carol@outlook.test", "common", orgsOnly)).toMatchObject({ ok: false, text: expect.stringContaining("AADSTS500200") });
    expect(await result("carol@outlook.test", "consumers", orgsOnly)).toMatchObject({ ok: false, text: expect.stringContaining("AADSTS9002332") });
    expect(await result("alice@contoso.test", "common", orgsOnly)).toMatchObject({ ok: true });
  });
});

describe("authorize: consent policy", () => {
  it("grants every requested scope by default", async () => {
    const fake = await makeFake();
    const body = await signIn(fake, "alice@contoso.test");
    expect(body.scope.split(" ")).toEqual([`${GRAPH}Calendars.ReadWrite`, `${GRAPH}Mail.Send`]);
  });

  it("withholds the scopes an account's consent policy names (partial consent)", async () => {
    const fake = await makeFake({
      ...BASE_SEED,
      accounts: [
        {
          provider: "microsoft",
          address: "partial@contoso.test",
          tenant: TENANT_A,
          attributes: { consent: { withhold: ["Mail.Send"] } },
        },
      ],
    });
    const body = await signIn(fake, "partial@contoso.test");
    expect(body.scope).toBe(`${GRAPH}Calendars.ReadWrite`);
    expect(decodeJwt(body.access_token).payload.scp.split(" ")).not.toContain("Mail.Send");
  });

  it("redirects access_denied with error_subcode=cancel when the account declines", async () => {
    const fake = await makeFake({
      ...BASE_SEED,
      accounts: [{ provider: "microsoft", address: "no@contoso.test", tenant: TENANT_A, attributes: { consent: { decline: true } } }],
    });
    const { params } = redirected(await authorize(fake, { login_hint: "no@contoso.test" }));
    expect(params.get("error")).toBe("access_denied");
    expect(params.get("error_subcode")).toBe("cancel");
    expect(params.get("error_description")).toMatch(/^AADSTS65004/);
    expect(params.get("state")).toBe("st-1");
  });

  it("adds new scopes to earlier consent (incremental consent)", async () => {
    const fake = await makeFake();
    await signIn(fake, "alice@contoso.test", { scope: `openid offline_access ${GRAPH}Calendars.ReadWrite` });
    const body = await signIn(fake, "alice@contoso.test", { scope: `openid offline_access ${GRAPH}Mail.Read` });
    expect(body.scope.split(" ").sort()).toEqual([`${GRAPH}Calendars.ReadWrite`, `${GRAPH}Mail.Read`]);
  });

  it("accepts the short Graph scope form and echoes the full one", async () => {
    const fake = await makeFake();
    const body = await signIn(fake, "alice@contoso.test", { scope: "openid calendars.readwrite" });
    expect(body.scope).toBe(`${GRAPH}Calendars.ReadWrite`);
  });
});

describe("authorize: determinism", () => {
  it("mints the same codes for the same seed and requests", async () => {
    const codes = async () => {
      const fake = await makeFake();
      return [await codeFor(fake, "alice@contoso.test"), await codeFor(fake, "carol@outlook.test")];
    };
    expect(await codes()).toEqual(await codes());
  });

  it("works without the seed helpers: a fresh fake refuses an unseeded client", async () => {
    const fake = createFake({ seed: "x", clock: { realNow: () => REAL, startAt: PINNED }, modules: [entra] });
    const res = await fake.handle(
      new Request(`https://login.microsoftonline.com/common/oauth2/v2.0/authorize?client_id=${CLIENT}&response_type=code&scope=openid`),
    );
    expect(res.status).toBe(400);
    expect(await res.text()).toContain("AADSTS700016");
  });

  it("exchanges a code minted at a tenant endpoint at that endpoint", async () => {
    const fake = await makeFake();
    const code = await codeFor(fake, "alice@contoso.test", {}, TENANT_A);
    expect((await exchange(fake, code, {}, TENANT_A)).status).toBe(200);
  });
});
