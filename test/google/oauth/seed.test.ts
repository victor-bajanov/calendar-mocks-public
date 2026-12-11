import { describe, expect, it } from "vitest";
import { createFake } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { control, setup } from "./helpers.ts";

describe("google oauth seed section", () => {
  it("adds Google accounts to the directory with numeric subject ids", async () => {
    const fake = await setup();
    const alice = fake.store.directory.findAccount("google", "alice@example.test")!;
    expect(alice.provider).toBe("google");
    expect(alice.displayName).toBe("Alice Example");
    expect(alice.subject).toMatch(/^1\d{20}$/);
    const bob = fake.store.directory.findAccount("google", "bob@work.example.test")!;
    expect(bob.tenant).toBe("t-work");
    expect(bob.subject).not.toBe(alice.subject);
  });

  it("keeps a seeded id and the scope policy", async () => {
    const fake = createFake({ modules: [googleOAuth] });
    const res = await control(fake, "POST", "/__fake/seed", {
      googleOAuth: {
        accounts: [{ email: "c@example.test", id: "100000000000000000042", deniedScopes: ["https://www.googleapis.com/auth/calendar.acls"] }],
      },
    });
    expect(res.status).toBe(200);
    const c = fake.store.directory.findAccount("google", "c@example.test")!;
    expect(c.subject).toBe("100000000000000000042");
    expect(c.attributes.deniedScopes).toEqual(["https://www.googleapis.com/auth/calendar.acls"]);
  });

  it("gives accounts seeded through the core section Google-shaped subjects too", async () => {
    const fake = createFake({ modules: [googleOAuth] });
    await control(fake, "POST", "/__fake/seed", { accounts: [{ provider: "google", address: "d@example.test" }] });
    expect(fake.store.directory.findAccount("google", "d@example.test")!.subject).toMatch(/^1\d{20}$/);
  });

  it.each([
    ["an unknown client field", { clients: [{ clientId: "x", clientSecret: "y", colour: "red" }] }],
    ["a client without a secret", { clients: [{ clientId: "x" }] }],
    ["an unknown client type", { clients: [{ clientId: "x", clientSecret: "y", type: "tv" }] }],
    ["a web client without redirect URIs", { clients: [{ clientId: "x", clientSecret: "y", type: "web" }] }],
    ["a duplicate client", { clients: [{ clientId: "x", clientSecret: "y", type: "installed" }, { clientId: "x", clientSecret: "z", type: "installed" }] }],
    ["an unknown account field", { accounts: [{ email: "e@example.test", shoe: 9 }] }],
    ["an unticked basic scope", { accounts: [{ email: "e@example.test", deniedScopes: ["openid"] }] }],
    ["an unknown section key", { robots: [] }],
  ])("rejects %s and rolls the whole seed back", async (_what, section) => {
    const fake = createFake({ modules: [googleOAuth] });
    const res = await control(fake, "POST", "/__fake/seed", {
      accounts: [{ provider: "google", address: "keep-out@example.test" }],
      googleOAuth: section,
    });
    expect(res.status).toBe(400);
    expect(((await res.json()) as { error: string }).error).toBe("invalid_seed");
    expect(fake.store.directory.accounts()).toEqual([]);
  });

  it("refuses a second seed of a client id already registered", async () => {
    const fake = await setup();
    const res = await control(fake, "POST", "/__fake/seed", {
      googleOAuth: { clients: [{ clientId: "client-web", clientSecret: "s", type: "installed" }] },
    });
    expect(res.status).toBe(400);
  });

  it("empties clients and grants on reset", async () => {
    const fake = await setup();
    await control(fake, "POST", "/__fake/reset", {});
    const state = (await (await control(fake, "GET", "/__fake/state")).json()) as {
      store: { slots: Record<string, { clients: Record<string, unknown> }> };
    };
    expect(state.store.slots["google.oauth.state"]!.clients).toEqual({});
  });
});
