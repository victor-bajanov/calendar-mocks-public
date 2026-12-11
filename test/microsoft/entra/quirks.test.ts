import { describe, expect, it } from "vitest";
import { CLIENT, codeFor, control, decodeJwt, exchange, makeFake, SECRET, signIn, token } from "./helpers.ts";
import type { Fake } from "../../../src/index.ts";

const refresh = (fake: Fake, refreshToken: string) =>
  token(fake, { grant_type: "refresh_token", client_id: CLIENT, client_secret: SECRET, refresh_token: refreshToken });

async function setQuirks(fake: Fake, quirks: unknown[]): Promise<void> {
  const res = await control(fake, "PUT", "/quirks", { quirks });
  if (res.status !== 200) throw new Error(`quirks refused: ${JSON.stringify(res.body)}`);
}

describe("refresh_invalid_grant (Entra)", () => {
  it("answers a refresh with invalid_grant AADSTS50173, scoped by account, leaving the grant usable once spent", async () => {
    const fake = await makeFake();
    const alice = await signIn(fake, "alice@contoso.test");
    const bob = await signIn(fake, "bob@fabrikam.test");
    await setQuirks(fake, [{ name: "refresh_invalid_grant", scope: { accounts: ["alice@contoso.test"] }, times: 1 }]);

    const res = await refresh(fake, alice.refresh_token!);
    expect(res.status).toBe(400);
    expect(res.body).toMatchObject({ error: "invalid_grant", error_codes: [50173] });
    expect(res.body.error_description).toMatch(/^AADSTS50173: The provided grant has expired due to it being revoked/);
    expect((await refresh(fake, bob.refresh_token!)).status).toBe(200);
    expect((await refresh(fake, alice.refresh_token!)).status).toBe(200);
  });

  it("leaves the authorization-code redemption alone", async () => {
    const fake = await makeFake();
    await setQuirks(fake, [{ name: "refresh_invalid_grant" }, { name: "refresh_interaction_required" }]);
    const code = await codeFor(fake, "alice@contoso.test");
    expect((await exchange(fake, code)).status).toBe(200);
  });
});

describe("refresh_interaction_required (Entra)", () => {
  it("answers a refresh with interaction_required AADSTS50076 (MFA / Conditional Access)", async () => {
    const fake = await makeFake();
    const alice = await signIn(fake, "alice@contoso.test");
    await setQuirks(fake, [{ name: "refresh_interaction_required" }]);
    const res = await refresh(fake, alice.refresh_token!);
    expect(res.status).toBe(400);
    expect(res.body).toMatchObject({ error: "interaction_required", error_codes: [50076] });
    expect(res.body.error_description).toMatch(/^AADSTS50076: .*multi-factor authentication/);
  });
});

describe("partial_scope_grant (Entra)", () => {
  it("withholds the named scopes on the consent page: token scope, access token scp, id_token and later refreshes reflect it", async () => {
    const fake = await makeFake();
    await setQuirks(fake, [{ name: "partial_scope_grant", params: { scopes: ["https://graph.microsoft.com/Calendars.ReadWrite", "email"] } }]);
    const t = await signIn(fake, "alice@contoso.test");
    expect(t.scope.split(" ")).not.toContain("https://graph.microsoft.com/Calendars.ReadWrite");
    expect(t.scope.split(" ")).toContain("https://graph.microsoft.com/Mail.Send");
    expect(decodeJwt(t.access_token).payload.scp.split(" ")).not.toContain("Calendars.ReadWrite");
    expect(decodeJwt(t.id_token!).payload.email).toBeUndefined();

    await setQuirks(fake, []);
    const again = await refresh(fake, t.refresh_token!);
    expect(again.body.scope.split(" ")).not.toContain("https://graph.microsoft.com/Calendars.ReadWrite");
  });

  it("ignores scopes Entra doesn't model (another provider's), and is scoped by account", async () => {
    const fake = await makeFake();
    await setQuirks(fake, [
      { name: "partial_scope_grant", params: { scopes: ["https://www.googleapis.com/auth/calendar.events"] } },
      { name: "partial_scope_grant", params: { scopes: ["Mail.Send"] }, scope: { accounts: ["bob@fabrikam.test"] } },
    ]);
    const t = await signIn(fake, "alice@contoso.test");
    expect(t.scope.split(" ")).toContain("https://graph.microsoft.com/Calendars.ReadWrite");
    expect(t.scope.split(" ")).toContain("https://graph.microsoft.com/Mail.Send");
  });

  it("refuses bad params", async () => {
    const fake = await makeFake();
    for (const params of [undefined, {}, { scopes: [] }, { scopes: [""] }, { scopes: ["x"], other: 1 }]) {
      const res = await control(fake, "PUT", "/quirks", { quirks: [{ name: "partial_scope_grant", params }] });
      expect(res.status, JSON.stringify(params)).toBe(400);
    }
  });
});
