import { describe, expect, it } from "vitest";
import { control, decodeJwt, makeFake, signIn } from "./helpers.ts";

describe("unverified_email_claim", () => {
  it("is listed with what it reproduces", async () => {
    const fake = await makeFake();
    const info = (await control(fake, "GET", "/quirks")).body.available.find((q: any) => q.name === "unverified_email_claim");
    expect(info).toMatchObject({ module: "entra", intercepts: false });
    expect(info.cites).not.toBe("");
  });

  it("issues a work account's id_token with email but without xms_edov", async () => {
    const fake = await makeFake();
    expect(decodeJwt((await signIn(fake, "alice@contoso.test")).id_token!).payload.xms_edov).toBe(true);
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "unverified_email_claim" }] })).status).toBe(200);
    const { payload } = decodeJwt((await signIn(fake, "alice@contoso.test")).id_token!);
    expect(payload.email).toBe("alice@contoso.test");
    expect(payload).not.toHaveProperty("xms_edov");
    expect(payload.preferred_username).toBe("alice@contoso.test");
  });

  it("scopes by the signed-in account, and stops after times", async () => {
    const fake = await makeFake();
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "unverified_email_claim", times: 1, scope: { accounts: ["alice@contoso.test"] } }] });
    expect(decodeJwt((await signIn(fake, "bob@fabrikam.test")).id_token!).payload.xms_edov).toBe(true);
    expect(decodeJwt((await signIn(fake, "alice@contoso.test")).id_token!).payload).not.toHaveProperty("xms_edov");
    expect(decodeJwt((await signIn(fake, "alice@contoso.test")).id_token!).payload.xms_edov).toBe(true);
  });

  it("spends no use on a token without an email claim", async () => {
    const fake = await makeFake();
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "unverified_email_claim" }] });
    await signIn(fake, "alice@contoso.test", { scope: "openid profile https://graph.microsoft.com/Calendars.ReadWrite" });
    expect((await control(fake, "GET", "/quirks")).body.active[0].fired).toBe(0);
  });
});
