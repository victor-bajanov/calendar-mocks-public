/**
 * Named quirk profiles (`quirk-profiles`): ready-made sets of quirk
 * activations a run turns on in one go, with `PUT /__fake/quirks
 * {"profile": "<name>", "quirks": [...]}` (explicit quirks go on top), with
 * `applyQuirkProfile(fake, name)` right after `createFake`, or with
 * `npm run serve -- --quirk-profile <name>`.
 *
 * - `default`: none; well-behaved and instant (the framework's own).
 * - `realistic`: what a healthy live run sees anyway: a new share takes a
 *   couple of reads to show, notifications arrive a little late, and the
 *   occasional one arrives twice.
 * - `hostile`: throttling bursts on both providers' calendar endpoints (Google
 *   Calendar; Graph calendar, getSchedule and directory, attendee responses), and
 *   lost notifications.
 *
 * Profiles are built from quirk names; the modules that define those names
 * are mounted separately. Activations are checked when a profile is
 * applied, not when it is defined, so a profile naming a quirk that no
 * mounted module defines is refused then with `unknown quirk "<name>"`
 * (the control plane's 400). Mount this module once, after the provider
 * modules (`DEFAULT_MODULES` ends with it).
 */

import { defineModule, type FakeModule } from "../core/module.ts";
import type { Fake } from "../core/fake.ts";
import { quirks, type QuirkActivation } from "../shared/quirks.ts";

export interface QuirkProfile {
  description: string;
  quirks: QuirkActivation[];
}

export const QUIRK_PROFILES: Readonly<Record<"realistic" | "hostile", QuirkProfile>> = {
  realistic: {
    description: "small propagation and notification delays, and an occasional duplicate notification",
    quirks: [
      // A grantee's first two reads after a share (Google ACL or Graph calendarPermissions) still see the old role.
      { name: "sharing_propagation_delay", params: { calls: 2 } },
      // Notifications go out after half a second instead of the default 100 ms.
      { name: "webhook_delay", params: { ms: 500 } },
      // Two notifications in the run arrive twice.
      { name: "webhook_duplicate", times: 2 },
    ],
  },
  hostile: {
    description: "throttling bursts on both providers' calendar endpoints (429 and 503, with Retry-After), and lost notifications",
    quirks: [
      // The first of every 4 calendar requests is a 429.
      { name: "throttle", params: { status: 429, n: 1, every: 4, retry_after: 1 } },
      // Of those that pass, the first of every 9 is a 503.
      { name: "throttle", params: { status: 503, n: 1, every: 9, retry_after: 1 } },
      // The first three notifications of the run are lost.
      { name: "webhook_drop", times: 3 },
    ],
  },
};

export const quirkProfiles: FakeModule = defineModule({
  name: "quirk-profiles",
  setup(ctx) {
    const q = quirks(ctx);
    for (const [name, profile] of Object.entries(QUIRK_PROFILES)) q.defineProfile(name, profile.quirks, profile.description);
  },
});

/**
 * Applies the named profile to `fake` (replacing its active quirks) through
 * its control plane; throws with the control plane's message when the
 * profile is unknown or names a quirk no mounted module defines.
 */
export async function applyQuirkProfile(fake: Fake, profile: string): Promise<void> {
  const res = await fake.handle(
    new Request("http://127.0.0.1/__fake/quirks", { method: "PUT", headers: { "content-type": "application/json" }, body: JSON.stringify({ profile }) }),
    { allowControl: true, caller: "control" },
  );
  if (res.status === 200) return;
  const text = await res.text();
  let message = text;
  try {
    const body = JSON.parse(text) as { message?: unknown };
    if (typeof body.message === "string") message = body.message;
  } catch {
    // not JSON: keep the text
  }
  throw new Error(`quirk profile ${JSON.stringify(profile)} not applied (${res.status}): ${message}`);
}
