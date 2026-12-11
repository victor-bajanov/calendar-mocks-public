import { describe, expect, it } from "vitest";
import { fullToken, graph, graphErrorCode, makeFake, SCOPE_CAL_ONLY, SEED, TENANT_A, tokenFor } from "./helpers.ts";

const SEED_MAIL = {
  ...SEED,
  accounts: [
    ...SEED.accounts,
    { provider: "microsoft", address: "erin@contoso.test", tenant: TENANT_A, displayName: "Erin Example", attributes: { mail: "erin.mail@contoso.test" }, aliases: ["e@contoso.test"] },
  ],
};

describe("GET /users/{id | userPrincipalName}", () => {
  it("returns $select'ed properties by UPN (any case) or object id", async () => {
    const fake = await makeFake(SEED_MAIL);
    const alice = await fullToken(fake, "alice@contoso.test");
    const erin = fake.store.directory.findAccount("microsoft", "erin@contoso.test")!;
    for (const who of ["erin@contoso.test", "ERIN@contoso.test", erin.subject]) {
      const res = await graph(fake, "GET", `/users/${encodeURIComponent(who)}?$select=id,mail,userPrincipalName`, { token: alice });
      expect(res.status, who).toBe(200);
      expect(res.body).toEqual({
        "@odata.context": "https://graph.microsoft.com/v1.0/$metadata#users(id,mail,userPrincipalName)/$entity",
        id: erin.subject,
        mail: "erin.mail@contoso.test",
        userPrincipalName: "erin@contoso.test",
      });
    }
  });

  it("returns the default property set without $select", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    const res = await graph(fake, "GET", "/users/dave@contoso.test", { token: alice });
    expect(res.status).toBe(200);
    expect(Object.keys(res.body).sort()).toEqual(
      ["@odata.context", "businessPhones", "displayName", "givenName", "id", "jobTitle", "mail", "mobilePhone", "officeLocation", "preferredLanguage", "surname", "userPrincipalName"].sort(),
    );
    expect(res.body).toMatchObject({ displayName: "Dave Example", mail: "dave@contoso.test", userPrincipalName: "dave@contoso.test" });
  });

  it("is 404 Request_ResourceNotFound for a mail address that isn't the UPN, an alias, another tenant or nobody", async () => {
    const fake = await makeFake(SEED_MAIL);
    const alice = await fullToken(fake, "alice@contoso.test");
    for (const who of ["erin.mail@contoso.test", "e@contoso.test", "bob@fabrikam.test", "nobody@contoso.test", "gina@example.com"]) {
      const res = await graph(fake, "GET", `/users/${who}?$select=id`, { token: alice });
      expect(res.status, who).toBe(404);
      expect(graphErrorCode(res)).toBe("Request_ResourceNotFound");
    }
  });

  it("needs User.ReadBasic.All (403 Authorization_RequestDenied) and refuses an unknown $select property", async () => {
    const fake = await makeFake();
    const cal = await tokenFor(fake, "alice@contoso.test", SCOPE_CAL_ONLY);
    const denied = await graph(fake, "GET", "/users/dave@contoso.test?$select=id", { token: cal });
    expect(denied.status).toBe(403);
    expect(graphErrorCode(denied)).toBe("Authorization_RequestDenied");
    const dave = await fullToken(fake, "dave@contoso.test");
    const bad = await graph(fake, "GET", "/users/alice@contoso.test?$select=id,nope", { token: dave });
    expect(bad.status).toBe(400);
    expect(graphErrorCode(bad)).toBe("Request_BadRequest");
  });
});

describe("GET /users", () => {
  it("filters by mail or userPrincipalName, case-insensitively, within the tenant", async () => {
    const fake = await makeFake(SEED_MAIL);
    const alice = await fullToken(fake, "alice@contoso.test");
    const erin = fake.store.directory.findAccount("microsoft", "erin@contoso.test")!;
    const list = async (filter: string, extra = "") => {
      const u = new URL("https://graph.microsoft.com/v1.0/users");
      u.searchParams.set("$filter", filter);
      u.searchParams.set("$select", "id,mail,userPrincipalName");
      u.searchParams.set("$top", "2");
      const res = await graph(fake, "GET", u.toString() + extra, { token: alice });
      expect(res.status, `${filter}: ${JSON.stringify(res.body)}`).toBe(200);
      return res.body;
    };
    const one = await list("mail eq 'ERIN.MAIL@contoso.test'");
    expect(one["@odata.context"]).toBe("https://graph.microsoft.com/v1.0/$metadata#users(id,mail,userPrincipalName)");
    expect(one.value).toEqual([{ id: erin.subject, mail: "erin.mail@contoso.test", userPrincipalName: "erin@contoso.test" }]);
    expect((await list("mail eq 'erin@contoso.test'")).value).toEqual([]);
    expect((await list("mail eq 'bob@fabrikam.test'")).value).toEqual([]);
    const both = await list("mail eq 'erin.mail@contoso.test' or userPrincipalName eq 'dave@contoso.test'");
    expect(both.value.map((u: any) => u.userPrincipalName).sort()).toEqual(["dave@contoso.test", "erin@contoso.test"]);
    expect((await list("(mail eq 'erin.mail@contoso.test') and userPrincipalName eq 'dave@contoso.test'")).value).toEqual([]);
    expect((await list("displayName eq 'O''Brien'")).value).toEqual([]);
  });

  it("pages with $top and @odata.nextLink, and counts only under ConsistencyLevel: eventual", async () => {
    const fake = await makeFake(SEED_MAIL);
    const alice = await fullToken(fake, "alice@contoso.test");
    const first = await graph(fake, "GET", "/users?$select=userPrincipalName&$top=2", { token: alice });
    expect(first.status).toBe(200);
    expect(first.body.value).toHaveLength(2);
    const next = await graph(fake, "GET", first.body["@odata.nextLink"], { token: alice });
    expect(next.body.value).toHaveLength(1);
    expect(next.body["@odata.nextLink"]).toBeUndefined();
    expect([...first.body.value, ...next.body.value].map((u: any) => u.userPrincipalName).sort()).toEqual(["alice@contoso.test", "dave@contoso.test", "erin@contoso.test"]);

    const noLevel = await graph(fake, "GET", "/users?$count=true", { token: alice });
    expect(noLevel.status).toBe(400);
    const counted = await graph(fake, "GET", "/users?$count=true&$filter=userPrincipalName eq 'dave@contoso.test'", { token: alice, headers: { consistencylevel: "eventual" } });
    expect(counted.status).toBe(200);
    expect(counted.body["@odata.count"]).toBe(1);
  });

  it("refuses a malformed filter (400) and an unmodelled one (501)", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, "alice@contoso.test");
    for (const f of ["mail eq", "mail eq 'x' or", "nope eq 'x'", "mail eq 'x"]) {
      const res = await graph(fake, "GET", `/users?$filter=${encodeURIComponent(f)}`, { token: alice });
      expect(res.status, f).toBe(400);
      expect(graphErrorCode(res)).toBe("Request_BadRequest");
    }
    const lambda = await graph(fake, "GET", `/users?$filter=${encodeURIComponent("proxyAddresses/any(x:x eq 'smtp:a@contoso.test')")}`, { token: alice });
    expect(lambda.status).toBe(501);
    expect((await graph(fake, "GET", "/users?$top=1000", { token: alice })).status).toBe(400);
  });
});
