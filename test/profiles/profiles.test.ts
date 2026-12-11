import { describe, expect, it } from "vitest";
import { applyQuirkProfile, createFake, DEFAULT_MODULES, QUIRK_PROFILES, quirkProfiles, type Fake } from "../../src/index.ts";
import { googleOAuth } from "../../src/google/oauth/index.ts";
import { googleCalendar } from "../../src/google/calendar/index.ts";
import { makeFake as makeGraphFake, SEED } from "../microsoft/graph-calendar/helpers.ts";
import { fullToken, graph, scheduleBody } from "../microsoft/directory/helpers.ts";
import { CONSUMER_WORDS } from "../shared/consumer-words.ts";

async function control(fake: Fake, method: string, path: string, body?: unknown): Promise<{ status: number; body: any }> {
  const res = await fake.handle(
    new Request(`http://127.0.0.1/__fake${path}`, {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );
  return { status: res.status, body: await res.json() };
}

/** Each profile's activations, exactly. */
const PROFILES: Record<string, unknown[]> = {
  default: [],
  realistic: [
    { name: "sharing_propagation_delay", params: { calls: 2 } },
    { name: "webhook_delay", params: { ms: 500 } },
    { name: "webhook_duplicate", times: 2 },
  ],
  hostile: [
    { name: "throttle", params: { status: 429, n: 1, every: 4, retry_after: 1 } },
    { name: "throttle", params: { status: 503, n: 1, every: 9, retry_after: 1 } },
    { name: "webhook_drop", times: 3 },
  ],
};
const EXPECTED: Record<string, string[]> = Object.fromEntries(
  Object.entries(PROFILES).map(([name, quirks]) => [name, quirks.map((q) => (q as { name: string }).name)]),
);


describe("quirk profiles", () => {
  it("are mounted by DEFAULT_MODULES and listed with their activations", async () => {
    const fake = createFake({ modules: DEFAULT_MODULES });
    const { body } = await control(fake, "GET", "/quirks");
    expect(Object.fromEntries(body.profiles.map((p: any) => [p.name, p.quirks]))).toEqual(PROFILES);
    for (const p of body.profiles) {
      if (p.name !== "default") expect(p.description, p.name).not.toBe("");
      expect(p.description, p.name).not.toMatch(CONSUMER_WORDS);
    }
    expect(Object.keys(QUIRK_PROFILES).sort()).toEqual(["hostile", "realistic"]);
  });

  it("realistic's sharing delay applies to every module that defines it (Google and Graph)", async () => {
    const fake = createFake({ modules: DEFAULT_MODULES });
    const { body } = await control(fake, "PUT", "/quirks", { profile: "realistic" });
    expect(body.active[0]).toMatchObject({ name: "sharing_propagation_delay", modules: ["google.sharing", "graph-directory"] });
    const hostile = await control(fake, "PUT", "/quirks", { profile: "hostile" });
    for (const q of hostile.body.active.filter((a: any) => a.name === "throttle")) {
      expect(q.modules.sort()).toEqual(["google.calendar", "graph-attendees", "graph-calendar", "graph-directory"]);
    }
  });

  it("hostile throttles every calendar endpoint, Graph getSchedule included", async () => {
    const fake = await makeGraphFake(SEED, [...DEFAULT_MODULES]);
    const token = await fullToken(fake, "alice@contoso.test");
    await applyQuirkProfile(fake, "hostile");
    const res = await graph(fake, "POST", "/me/calendar/getSchedule", { token, body: scheduleBody(["dave@contoso.test"]) });
    expect(res.status).toBe(429);
    expect(res.headers.get("retry-after")).toBe("1");
  });

  for (const profile of ["realistic", "hostile"]) {
    it(`${profile}: applies through PUT /__fake/quirks {profile}, with explicit quirks on top`, async () => {
      const fake = createFake({ modules: DEFAULT_MODULES });
      const res = await control(fake, "PUT", "/quirks", { profile, quirks: [{ name: "sync_token_gone" }] });
      expect(res.status).toBe(200);
      expect(res.body.profile).toBe(profile);
      expect(res.body.active.map((q: any) => [q.name, q.source])).toEqual([
        ...EXPECTED[profile]!.map((n) => [n, `profile:${profile}`]),
        ["sync_token_gone", "explicit"],
      ]);
      // {} clears the profile too.
      expect((await control(fake, "PUT", "/quirks", {})).body).toMatchObject({ profile: "default", active: [] });
    });
  }

  it("names a quirk no mounted module defines: a clear error when applied, nothing changed", async () => {
    const fake = createFake({ modules: [googleOAuth, googleCalendar, quirkProfiles] });
    await control(fake, "PUT", "/quirks", { quirks: [{ name: "throttle" }] });
    const res = await control(fake, "PUT", "/quirks", { profile: "realistic" });
    expect(res.status).toBe(400);
    expect(res.body).toEqual({ error: "invalid_quirks", message: 'profile realistic[0]: unknown quirk "sharing_propagation_delay"' });
    expect((await control(fake, "GET", "/quirks")).body.active.map((q: any) => q.name)).toEqual(["throttle"]);
    // hostile's throttle is mounted here, but its webhook_drop needs a module using the webhook dispatcher.
    const hostile = await control(fake, "PUT", "/quirks", { profile: "hostile" });
    expect(hostile.body.message).toBe('profile hostile[2]: unknown quirk "webhook_drop"');
  });

  it("applyQuirkProfile: applies a profile by name to a fake (e.g. right after creating it), or throws", async () => {
    const fake = createFake({ modules: DEFAULT_MODULES });
    await applyQuirkProfile(fake, "hostile");
    expect((await control(fake, "GET", "/quirks")).body.profile).toBe("hostile");
    await expect(applyQuirkProfile(fake, "nope")).rejects.toThrow(/unknown profile "nope"/);
    await expect(applyQuirkProfile(createFake({ modules: [googleOAuth, googleCalendar, quirkProfiles] }), "realistic")).rejects.toThrow(
      /unknown quirk "sharing_propagation_delay"/,
    );
    // A fake without the profiles module: the profile is unknown.
    await expect(applyQuirkProfile(createFake({ modules: [googleOAuth, googleCalendar] }), "hostile")).rejects.toThrow(/unknown profile "hostile"/);
  });

  it("refuses a second quirk-profiles module on one fake", () => {
    expect(() => createFake({ modules: [...DEFAULT_MODULES, { ...quirkProfiles, name: "quirk-profiles-2" }] })).toThrow(/already defined/);
  });

  it("an applied profile survives reset and a snapshot round trip", async () => {
    const fake = createFake({ modules: DEFAULT_MODULES });
    const set = await control(fake, "PUT", "/quirks", { profile: "realistic", quirks: [{ name: "throttle", times: 1 }] });
    expect(set.status).toBe(200);
    const before = set.body.active;
    expect(before.map((q: any) => q.name)).toEqual([...EXPECTED.realistic!, "throttle"]);

    const snap = await control(fake, "GET", "/snapshot");
    expect((await control(fake, "POST", "/reset", {})).status).toBe(200);
    expect((await control(fake, "GET", "/quirks")).body.active).toEqual(before);
    expect((await control(fake, "PUT", "/snapshot", snap.body)).status).toBe(200);
    const after = await control(fake, "GET", "/quirks");
    expect(after.body.profile).toBe("realistic");
    expect(after.body.active).toEqual(before);
  });
});
