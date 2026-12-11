/**
 * The quirk catalogue (batches 1 and 2), end to end on a fake that mounts every
 * provider module: each name is listed where it should be, set through the
 * control plane, and kept by reset and by a snapshot round trip.
 */

import { describe, expect, it } from "vitest";
import { createFake, DEFAULT_MODULES, type Fake } from "../../src/index.ts";
import { CONSUMER_WORDS } from "./consumer-words.ts";

/** Quirk name -> the modules that define it. */
const CATALOGUE: Record<string, string[]> = {
  sharing_propagation_delay: ["google.sharing", "graph-directory"],
  exchange_freebusy_stuck: ["graph-directory"],
  subscription_refused: ["graph-subscriptions"],
  graph_subscription_refused: ["graph-subscriptions"],
  refresh_invalid_grant: ["google.oauth", "entra"],
  refresh_interaction_required: ["google.oauth", "entra"],
  partial_scope_grant: ["google.oauth", "entra"],
  webhook_drop: ["webhooks"],
  webhook_duplicate: ["webhooks"],
  webhook_delay: ["webhooks"],
  webhook_reorder: ["webhooks"],
  webhook_burst: ["webhooks"],
  // Batch 2.
  sync_token_gone: ["google.calendar", "graph-calendar"],
  throttle: ["google.calendar", "graph-calendar", "graph-directory", "graph-attendees"],
  calendar_write_rejected: ["google.calendar", "graph-calendar"],
  msa_no_teams: ["graph-calendar"],
  graph_no_delete_notifications: ["graph-subscriptions"],
  unverified_email_claim: ["entra"],
  send_as_unverified: ["google.gmail"],
  // The original catalogue's `rsvp_reset_on_move` is the default (a moved
  // meeting's guests go back to needsAction); the switch is its opposite.
  rsvp_kept_on_time_change: ["google.attendees"],
  // Batch 3.
  hold_until_n: ["google.calendar", "graph-calendar", "graph-directory"],
};

const ACTIVATIONS = [
  { name: "sharing_propagation_delay", params: { ms: 60_000 } },
  { name: "exchange_freebusy_stuck", scope: { accounts: ["a@example.test"] } },
  { name: "graph_subscription_refused", params: { status: 400, code: "ExtensionError" } },
  { name: "refresh_invalid_grant", times: 2 },
  { name: "refresh_interaction_required", scope: { modules: ["entra"] } },
  { name: "partial_scope_grant", params: { scopes: ["https://www.googleapis.com/auth/calendar.events"] } },
  { name: "webhook_drop", times: 1 },
  { name: "webhook_duplicate" },
  { name: "webhook_delay", params: { ms: 250 } },
  { name: "webhook_reorder" },
  { name: "webhook_burst", params: { size: 3 } },
  { name: "sync_token_gone", times: 1 },
  { name: "throttle", params: { status: 503, n: 1, every: 5, retry_after: 2 }, scope: { accounts: ["a@example.test"] } },
  { name: "calendar_write_rejected", params: { status: 422, message: "Refused." } },
  { name: "msa_no_teams" },
  { name: "graph_no_delete_notifications", scope: { accounts: ["a@example.test"] } },
  { name: "unverified_email_claim" },
  { name: "send_as_unverified", times: 3 },
  { name: "rsvp_kept_on_time_change" },
  { name: "hold_until_n", params: { n: 2, maxHoldMs: 1000 }, scope: { routes: ["google.calendar/events.list"] } },
];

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

describe("the quirk catalogue", () => {
  it("lists each quirk under every module that implements it, citing a provider source", async () => {
    const fake = createFake({ modules: DEFAULT_MODULES });
    const { body } = await control(fake, "GET", "/quirks");
    const available = body.available as { name: string; module: string; description: string; cites: string }[];
    for (const [name, modules] of Object.entries(CATALOGUE)) {
      const defs = available.filter((d) => d.name === name);
      expect(defs.map((d) => d.module).sort(), name).toEqual([...modules].sort());
      for (const d of defs) {
        expect(d.cites, `${name} in ${d.module}`).not.toBe("");
        expect(`${d.description} ${d.cites}`, `${name} in ${d.module}`).not.toMatch(CONSUMER_WORDS);
      }
    }
  });

  it("is set through the control plane and kept by reset and by a snapshot round trip", async () => {
    const fake = createFake({ modules: DEFAULT_MODULES });
    const put = await control(fake, "PUT", "/quirks", { quirks: ACTIVATIONS });
    expect(put.status, JSON.stringify(put.body)).toBe(200);
    const before = (await control(fake, "GET", "/quirks")).body.active;
    expect(before.map((q: { name: string }) => q.name)).toEqual(ACTIVATIONS.map((a) => a.name));

    expect((await control(fake, "POST", "/reset", {})).status).toBe(200);
    expect((await control(fake, "GET", "/quirks")).body.active).toEqual(before);

    const snapshot = (await control(fake, "GET", "/snapshot")).body;
    const other = createFake({ modules: DEFAULT_MODULES });
    expect((await control(other, "PUT", "/quirks", { quirks: ACTIVATIONS })).status).toBe(200);
    expect((await control(other, "PUT", "/snapshot", snapshot)).status).toBe(200);
    expect((await control(other, "GET", "/quirks")).body.active.map((q: { name: string; params: unknown }) => [q.name, q.params])).toEqual(
      before.map((q: { name: string; params: unknown }) => [q.name, q.params]),
    );
    expect((await control(fake, "PUT", "/snapshot", snapshot)).status).toBe(200);
    expect((await control(fake, "GET", "/quirks")).body.active).toEqual(before);
  });
});
