import { describe, expect, it } from "vitest";
import { defineModule, json, type Fake } from "../../../src/index.ts";
import { authenticateGraphRequest, entra, requireGraphScope } from "../../../src/microsoft/entra/index.ts";
import { b64urlEncode, BASE_SEED, CLIENT, control, decodeJwt, makeFake, signIn, TENANT_A } from "./helpers.ts";

/** A stand-in Graph module: what M2–M5 do with the helper. */
const graphish = defineModule({
  name: "graphish",
  setup(ctx) {
    ctx.route({
      name: "me",
      method: "GET",
      host: "graph.microsoft.com",
      path: "/v1.0/me",
      handler: ({ request }) => {
        const p = authenticateGraphRequest(ctx, request);
        return json({ key: p.account.key, tenantId: p.tenantId, oid: p.oid, msa: p.msa, clientId: p.clientId, scopes: p.scopes });
      },
    });
    ctx.route({
      name: "send",
      method: "POST",
      host: "graph.microsoft.com",
      path: "/v1.0/me/sendMail",
      handler: ({ request }) => {
        requireGraphScope(ctx, request, authenticateGraphRequest(ctx, request), ["mail.send", "Mail.Send.Shared"]);
        return new Response(null, { status: 202 });
      },
    });
  },
});

async function graphFake() {
  return makeFake(BASE_SEED, { modules: [entra, graphish] });
}

async function me(fake: Fake, authorization?: string, headers: Record<string, string> = {}) {
  const res = await fake.handle(
    new Request("https://graph.microsoft.com/v1.0/me", { headers: { ...(authorization ? { authorization } : {}), ...headers } }),
  );
  return { status: res.status, headers: res.headers, body: (await res.json()) as any };
}

function expect401(res: { status: number; headers: Headers; body: any }, message: RegExp) {
  expect(res.status).toBe(401);
  expect(res.headers.get("www-authenticate")).toMatch(/^Bearer realm="", authorization_uri="https:\/\/login\.microsoftonline\.com\/common\/oauth2\/authorize", client_id="00000003-0000-0000-c000-000000000000"$/);
  expect(res.body).toEqual({
    error: {
      code: "InvalidAuthenticationToken",
      message: expect.stringMatching(message),
      innerError: { date: expect.stringMatching(/^\d{4}-\d\d-\d\dT\d\d:\d\d:\d\d$/), "request-id": expect.any(String), "client-request-id": expect.any(String) },
    },
  });
}

describe("authenticateGraphRequest", () => {
  it("resolves a bearer token to its account, tenant, app and scopes", async () => {
    const fake = await graphFake();
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const { access_token } = await signIn(fake, "alice@contoso.test");
    const res = await me(fake, `Bearer ${access_token}`);
    expect(res).toMatchObject({
      status: 200,
      body: {
        key: "microsoft:alice@contoso.test",
        tenantId: TENANT_A,
        oid: alice.subject,
        msa: false,
        clientId: CLIENT,
        scopes: ["Calendars.ReadWrite", "Mail.Send", "openid", "profile", "email"],
      },
    });
  });

  it("knows a personal account", async () => {
    const fake = await graphFake();
    const { access_token } = await signIn(fake, "carol@outlook.test");
    expect((await me(fake, `bearer ${access_token}`)).body).toMatchObject({ msa: true, key: "microsoft:carol@outlook.test" });
  });

  it("is 401 InvalidAuthenticationToken without a token", async () => {
    const fake = await graphFake();
    expect401(await me(fake), /^Access token is empty\.$/);
    expect401(await me(fake, "Bearer "), /^Access token is empty\.$/);
    expect401(await me(fake, "Basic abc"), /^Access token is empty\.$/);
  });

  it("echoes client-request-id", async () => {
    const fake = await graphFake();
    const res = await me(fake, undefined, { "client-request-id": "crid-1" });
    expect(res.body.error.innerError["client-request-id"]).toBe("crid-1");
  });

  it("is 401 for a token that isn't one of the fake's", async () => {
    const fake = await graphFake();
    expect401(await me(fake, "Bearer garbage"), /JWT is not well formed/);
    const { access_token } = await signIn(fake, "alice@contoso.test");
    const [h, p, s] = access_token.split(".");
    const payload = decodeJwt(access_token).payload;
    const forged = `${h}.${b64urlEncode(JSON.stringify({ ...payload, scp: `${payload.scp} Mail.Read` }))}.${s}`;
    expect401(await me(fake, `Bearer ${forged}`), /signature/i);
    expect(p).toBeTruthy();
  });

  it("is 401 once the token has expired on the fake's clock", async () => {
    const fake = await graphFake();
    const { access_token } = await signIn(fake, "alice@contoso.test");
    fake.clock.advance(3598_000);
    expect((await me(fake, `Bearer ${access_token}`)).status).toBe(200);
    fake.clock.advance(1000);
    expect401(await me(fake, `Bearer ${access_token}`), /^Lifetime validation failed, the token is expired\.$/);
  });

  it("is 401 for an id_token (wrong audience)", async () => {
    const fake = await graphFake();
    const { id_token } = await signIn(fake, "alice@contoso.test");
    expect401(await me(fake, `Bearer ${id_token}`), /Invalid audience/);
  });

  it("is 401 for a token minted under another seed", async () => {
    const fake = await graphFake();
    const { access_token } = await signIn(fake, "alice@contoso.test");
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    await control(fake, "POST", "/reset", { seed: "another" });
    await control(fake, "POST", "/seed", {
      ...BASE_SEED,
      accounts: [{ provider: "microsoft", address: "alice@contoso.test", tenant: TENANT_A, subject: alice.subject }],
    });
    expect401(await me(fake, `Bearer ${access_token}`), /signature/i);
  });

  it("is 401 when the account no longer exists", async () => {
    const fake = await graphFake();
    const { access_token } = await signIn(fake, "alice@contoso.test");
    await control(fake, "POST", "/reset", { seed: "entra-test" });
    await control(fake, "POST", "/seed", { tenants: BASE_SEED.tenants, entra: BASE_SEED.entra });
    expect401(await me(fake, `Bearer ${access_token}`), /user/i);
  });

  it("follows a renamed account", async () => {
    const fake = await graphFake();
    const { access_token } = await signIn(fake, "alice@contoso.test");
    fake.store.directory.renameAccount("microsoft:alice@contoso.test", "alice2@contoso.test");
    expect((await me(fake, `Bearer ${access_token}`)).body.key).toBe("microsoft:alice2@contoso.test");
  });
});

describe("requireGraphScope", () => {
  it("passes a token holding the scope and refuses one without it with 403 ErrorAccessDenied", async () => {
    const fake = await graphFake();
    const send = async (token: string) => {
      const res = await fake.handle(
        new Request("https://graph.microsoft.com/v1.0/me/sendMail", { method: "POST", headers: { authorization: `Bearer ${token}` } }),
      );
      return { status: res.status, body: res.status === 202 ? null : ((await res.json()) as any) };
    };
    expect((await send((await signIn(fake, "alice@contoso.test")).access_token)).status).toBe(202);
    const calOnly = await signIn(fake, "bob@fabrikam.test", { scope: "openid https://graph.microsoft.com/Calendars.ReadWrite" });
    expect(await send(calOnly.access_token)).toEqual({
      status: 403,
      body: {
        error: {
          code: "ErrorAccessDenied",
          message: "Access is denied. Check credentials and try again.",
          innerError: expect.objectContaining({ "request-id": expect.any(String) }),
        },
      },
    });
  });
});
