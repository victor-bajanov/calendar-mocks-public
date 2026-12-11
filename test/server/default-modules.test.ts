import { describe, expect, it } from "vitest";
import { ALL_MODULES, createFake, DEFAULT_MODULES, EXTRA_MODULES, GOOGLE_ATTENDEE_NOTIFICATIONS_OUTBOX, type Fake, type FakeModule } from "../../src/index.ts";

const PROVIDER_MODULES = [
  "google.oauth",
  "google.calendar",
  "google.channels",
  "google.gmail",
  "google.sharing",
  "google.attendees",
  "entra",
  "graph-calendar",
  "graph-mail",
  "graph-subscriptions",
  "graph-directory",
  "graph-attendees",
];

/** Not a provider: defines the named quirk profiles across the provider modules' quirks. */
const PROFILES_MODULE = "quirk-profiles";

/** google.attendees adds no routes of its own: it wraps the calendar's, and keeps an outbox. */
const ROUTE_MODULES = PROVIDER_MODULES.filter((m) => m !== "google.attendees");

const names = (modules: readonly { name: string }[]): string[] => modules.map((m) => m.name);

async function control(fake: Fake, path: string): Promise<any> {
  const res = await fake.handle(new Request(`http://127.0.0.1${path}`), { allowControl: true });
  expect(res.status).toBe(200);
  return res.json();
}

/** The modules serving routes on a fake that mounts `modules`; also checks the attendee outbox is there. */
async function routeModules(modules: readonly FakeModule[]): Promise<Set<string>> {
  const fake = createFake({ modules });
  const outboxes = (await control(fake, "/__fake/outbox")).outboxes as Record<string, unknown>;
  expect(Object.keys(outboxes)).toContain(GOOGLE_ATTENDEE_NOTIFICATIONS_OUTBOX);
  const body = (await control(fake, "/__fake/routes")) as { routes: { module: string }[] };
  return new Set(body.routes.map((r) => r.module));
}

describe("DEFAULT_MODULES", () => {
  it("is every provider module, each once, then the quirk profiles", () => {
    expect(new Set(names(DEFAULT_MODULES))).toEqual(new Set([...PROVIDER_MODULES, PROFILES_MODULE]));
    expect(names(DEFAULT_MODULES)).toHaveLength(PROVIDER_MODULES.length + 1);
    expect(names(DEFAULT_MODULES).at(-1)).toBe(PROFILES_MODULE);
  });

  it("mounts on one fake, and every module that has routes serves them", async () => {
    expect(await routeModules(DEFAULT_MODULES)).toEqual(new Set(ROUTE_MODULES));
  });

  it("mounts each module after the ones its README says to mount it after", () => {
    const at = (name: string): number => names(DEFAULT_MODULES).indexOf(name);
    const after: Record<string, string[]> = {
      "google.calendar": ["google.oauth"],
      "google.channels": ["google.oauth", "google.calendar"],
      "google.gmail": ["google.oauth"],
      "google.sharing": ["google.oauth", "google.calendar"],
      "google.attendees": ["google.oauth", "google.calendar"],
      "graph-calendar": ["entra"],
      "graph-mail": ["entra"],
      "graph-subscriptions": ["entra", "graph-calendar"],
      "graph-directory": ["entra", "graph-calendar"],
      "graph-attendees": ["entra", "graph-calendar"],
    };
    for (const [module, before] of Object.entries(after)) {
      for (const b of before) expect(at(b), `${b} before ${module}`).toBeLessThan(at(module));
    }
  });
});

describe("ALL_MODULES", () => {
  it("is DEFAULT_MODULES followed by the extras (smtp2go, turnstile), names unique", () => {
    expect(names(EXTRA_MODULES).sort()).toEqual(["smtp2go", "turnstile"]);
    expect(names(ALL_MODULES)).toEqual([...names(DEFAULT_MODULES), ...names(EXTRA_MODULES)]);
    expect(new Set(names(ALL_MODULES)).size).toBe(ALL_MODULES.length);
  });

  it("mounts on one fake, and every module that has routes serves them", async () => {
    expect(await routeModules(ALL_MODULES)).toEqual(new Set([...ROUTE_MODULES, "smtp2go", "turnstile"]));
  });
});
