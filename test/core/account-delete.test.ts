/**
 * POST /__fake/accounts/delete on a fake mounting every provider module: the
 * account's tokens die, its data goes, and a re-seeded account at the same
 * address starts empty.
 */
import { describe, expect, it } from "vitest";
import { createFake, DEFAULT_MODULES } from "../../src/index.ts";
import { BOB, START, call, control, insert, ok, seed, timed, token } from "../google/calendar/helpers.ts";
import { BASE_SEED, TENANT_A, authorize, makeFake, redirected, signIn } from "../microsoft/entra/helpers.ts";

const GOOGLE_SEED = {
  googleOAuth: {
    clients: [{ clientId: "client-web", clientSecret: "secret-web", type: "web", redirectUris: ["https://app.example.test/cb"] }],
    accounts: [{ email: BOB, name: "Bob Example" }],
  },
};

describe("deleting an account on every module", () => {
  it("kills its tokens, purges its calendar, and leaves the other provider's twin alone", async () => {
    const fake = createFake({ seed: "del", clock: { realNow: () => START, startAt: START }, modules: DEFAULT_MODULES });
    await seed(fake, { ...GOOGLE_SEED, accounts: [{ provider: "microsoft", address: BOB }] });
    const t = await token(fake, BOB);
    await insert(fake, t, timed("Planning", "2026-01-07T09:00:00Z", "2026-01-07T10:00:00Z"));
    const google = fake.store.directory.findAccount("google", BOB)!;

    const res = await control(fake, "POST", "/__fake/accounts/delete", { address: BOB, provider: "google" });
    expect(res.status).toBe(200);
    expect((await call(fake, t, "GET", "/calendars/primary/events")).status).toBe(401);
    const slots = JSON.stringify(fake.store.dump().slots);
    expect(slots).not.toContain(google.subject);
    expect(slots).not.toContain("Planning");
    expect(fake.store.directory.findAccount("microsoft", BOB)).toBeDefined();

    // A twin seeded at the same address starts with an empty calendar.
    await seed(fake, { googleOAuth: { accounts: GOOGLE_SEED.googleOAuth.accounts } });
    const fresh = await token(fake, BOB);
    expect((await ok(call(fake, fresh, "GET", "/calendars/primary/events"))).items).toEqual([]);
  });

  it("drops an Entra account's consent, so a twin with the same subject sees the consent screen", async () => {
    const SUBJECT = "00000000-0000-0000-0000-00000000aa01";
    const alice = { provider: "microsoft", address: "alice2@contoso.test", tenant: TENANT_A, subject: SUBJECT };
    const fake = await makeFake({ ...BASE_SEED, accounts: [alice] });
    await signIn(fake, alice.address);
    const del = await control(fake, "POST", "/__fake/accounts/delete", { address: alice.address });
    expect(del.status).toBe(200);
    expect(JSON.stringify(fake.store.dump().slots)).not.toContain(SUBJECT);
    const reseeded = await control(fake, "POST", "/__fake/seed", { accounts: [{ ...alice, attributes: { consent: { decline: true } } }] });
    expect(reseeded.status).toBe(200);
    const { params } = redirected(await authorize(fake, { login_hint: alice.address }));
    expect(params.get("error")).toBe("access_denied");
  });
});
