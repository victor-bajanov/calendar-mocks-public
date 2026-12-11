import { describe, expect, it } from "vitest";
import { createFake, defineModule, json } from "../../../src/index.ts";
import { googleBearer, googleOAuth } from "../../../src/google/oauth/index.ts";
import { CAL_ACLS, CAL_EVENTS, START, bearer, control, seed, signIn, WEB, DESKTOP } from "./helpers.ts";

const API = "https://www.googleapis.com/calendar/v3/probe";

/** A stand-in for another Google module (calendar, gmail) that authenticates with the helper. */
const probe = defineModule({
  name: "probe",
  setup(ctx) {
    const auth = googleBearer(ctx);
    ctx.route({
      name: "probe",
      method: "GET",
      host: "www.googleapis.com",
      path: "/calendar/v3/probe",
      handler: ({ request }) => {
        const who = auth(request, { anyOf: ["https://www.googleapis.com/auth/calendar", CAL_EVENTS] });
        return json({ address: who.account.address, scopes: who.scopes, clientId: who.clientId });
      },
    });
  },
});

async function setupWithProbe() {
  // The probe is mounted before the OAuth module: the helper resolves at request time.
  const fake = createFake({ seed: "g1", clock: { realNow: () => START, startAt: START }, modules: [probe, googleOAuth] });
  await seed(fake, {
    googleOAuth: {
      clients: [
        { clientId: WEB.clientId, clientSecret: WEB.clientSecret, type: "web", redirectUris: [WEB.redirect] },
        { clientId: DESKTOP.clientId, clientSecret: DESKTOP.clientSecret, type: "installed" },
      ],
      accounts: [{ email: "alice@example.test" }, { email: "bob@work.example.test" }],
    },
  });
  return fake;
}

describe("googleBearer, for other Google modules", () => {
  it("resolves a valid token to its account, scopes and client", async () => {
    const fake = await setupWithProbe();
    const t = await signIn(fake);
    const res = await fake.fetch(API, bearer(t.access_token));
    expect(res.status).toBe(200);
    expect(await res.json()).toEqual({ address: "alice@example.test", scopes: t.scope.split(" "), clientId: WEB.clientId });
  });

  it("answers Google's 403 insufficient-scope error when no acceptable scope was granted", async () => {
    const fake = await setupWithProbe();
    const t = await signIn(fake, { scope: `openid ${CAL_ACLS}` });
    const res = await fake.fetch(API, bearer(t.access_token));
    expect(res.status).toBe(403);
    expect(res.headers.get("www-authenticate")).toBe(
      'Bearer realm="https://accounts.google.com/", error="insufficient_scope", scope="https://www.googleapis.com/auth/calendar https://www.googleapis.com/auth/calendar.events"',
    );
    expect(await res.json()).toEqual({
      error: {
        code: 403,
        message: "Request had insufficient authentication scopes.",
        errors: [{ message: "Insufficient Permission", domain: "global", reason: "insufficientPermissions" }],
        status: "PERMISSION_DENIED",
        details: [
          {
            "@type": "type.googleapis.com/google.rpc.ErrorInfo",
            reason: "ACCESS_TOKEN_SCOPE_INSUFFICIENT",
            domain: "googleapis.com",
            // An API path the fake doesn't map to an RPC method names the service only.
            metadata: { service: "calendar-json.googleapis.com" },
          },
        ],
      },
    });
  });

  it("answers Google's 401 Login Required without credentials", async () => {
    const fake = await setupWithProbe();
    const res = await fake.fetch(API);
    expect(res.status).toBe(401);
    expect(await res.json()).toMatchObject({
      error: { code: 401, status: "UNAUTHENTICATED", errors: [{ reason: "required", message: "Login Required." }] },
    });
  });

  it("answers Google's 401 Invalid Credentials for an expired, revoked or malformed token", async () => {
    const fake = await setupWithProbe();
    const t = await signIn(fake);
    await control(fake, "POST", "/__fake/clock", { advanceMs: 3599 * 1000 - 1 });
    expect((await fake.fetch(API, bearer(t.access_token))).status).toBe(200);
    await control(fake, "POST", "/__fake/clock", { advanceMs: 1 });
    const expired = await fake.fetch(API, bearer(t.access_token));
    expect(expired.status).toBe(401);
    expect(await expired.json()).toMatchObject({
      error: { code: 401, status: "UNAUTHENTICATED", errors: [{ reason: "authError", message: "Invalid Credentials" }] },
    });
    expect((await fake.fetch(API, { headers: { authorization: "Basic abc" } })).status).toBe(401);
  });

  it("fails loudly when the OAuth module isn't mounted", async () => {
    const fake = createFake({ modules: [probe] });
    const res = await fake.fetch(API, bearer("ya29.x"));
    expect(res.status).toBe(500);
    expect(await res.text()).toContain("google.oauth");
  });

  it("still authenticates after a snapshot load (state lives in the store)", async () => {
    const fake = await setupWithProbe();
    const t = await signIn(fake);
    const dump = fake.store.dump();
    await control(fake, "POST", "/__fake/reset", {});
    expect((await fake.fetch(API, bearer(t.access_token))).status).toBe(401);
    fake.store.load(dump);
    expect((await fake.fetch(API, bearer(t.access_token))).status).toBe(200);
  });
});
