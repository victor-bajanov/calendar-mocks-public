/**
 * Shared fixtures for the Graph subscription tests: a fake with Entra, the
 * Graph calendar and the subscriptions module mounted, and an outbound
 * transport standing in for the subscriber's endpoint (it answers the
 * validation handshake by echoing the token, and records notifications).
 * Not a test file (vitest only collects `*.test.ts`).
 */

import { createFake, defineModule, type Fake, type FakeModule, type FetchLike } from "../../../src/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar, graphCalendars } from "../../../src/microsoft/graph-calendar/index.ts";
import { graphSubscriptions } from "../../../src/microsoft/subscriptions/index.ts";
import { control, PINNED, REAL, SEED, tokenFor } from "../graph-calendar/helpers.ts";

export { control, PINNED, REAL };
export { createEvent, eventBody, graph, graphErrorCode, SCOPE_RO, SCOPE_RW, SCOPE_SHARED, tokenFor } from "../graph-calendar/helpers.ts";

export const HOOK = "http://127.0.0.1:9300/webhook/graph";
export const LIFECYCLE = "http://127.0.0.1:9300/webhook/graph-lifecycle";

export interface Received {
  url: string;
  method: string;
  headers: Record<string, string>;
  body: string;
}

/** How the subscriber's endpoint answers. */
export interface Endpoint {
  /** Every request the fake sent out, in order. */
  received: Received[];
  /** Answers a validation request; default echoes the token as text/plain. */
  validate: (token: string, req: Request) => Response | Promise<Response>;
  /** Answers a notification; default 202. */
  notify: (body: any, req: Request) => Response | Promise<Response>;
}

export interface World {
  fake: Fake;
  endpoint: Endpoint;
  /** Notification bodies received (validation requests left out). */
  notifications(): any[];
}

export const echo = (token: string) => new Response(token, { status: 200, headers: { "content-type": "text/plain; charset=utf-8" } });

/** A module that lets `dave` read and write `alice`'s calendar (a delegate). */
const sharing = defineModule({
  name: "test-sharing",
  setup(ctx) {
    graphCalendars(ctx).addAccessRule(({ principal, owner }) => principal.address === "dave@contoso.test" && owner.address === "alice@contoso.test");
  },
});

export async function makeWorld(modules: FakeModule[] = [entra, graphCalendar, graphSubscriptions, sharing]): Promise<World> {
  const endpoint: Endpoint = {
    received: [],
    validate: (token) => echo(token),
    notify: () => new Response(null, { status: 202 }),
  };
  const outbound: FetchLike = async (input, init) => {
    const req = new Request(input, init);
    const body = await req.clone().text();
    endpoint.received.push({ url: req.url, method: req.method, headers: Object.fromEntries(req.headers), body });
    const token = new URL(req.url).searchParams.get("validationToken");
    if (token !== null) return endpoint.validate(token, req);
    return endpoint.notify(JSON.parse(body), req);
  };
  const fake = createFake({ seed: "graph-subscriptions-test", clock: { realNow: () => REAL, startAt: PINNED }, modules, outbound });
  const res = await control(fake, "POST", "/seed", SEED);
  if (res.status !== 200) throw new Error(`seed failed: ${JSON.stringify(res.body)}`);
  return {
    fake,
    endpoint,
    notifications: () => endpoint.received.filter((r) => !new URL(r.url).searchParams.has("validationToken")).map((r) => JSON.parse(r.body)),
  };
}

/** Delivers every pending notification now. */
export async function flush(fake: Fake) {
  return (await control(fake, "POST", "/webhooks/flush")).body;
}

/** The fake clock as an ISO instant, `minutes` from now. */
export function inMinutes(fake: Fake, minutes: number): string {
  return new Date(fake.clock.now() + minutes * 60_000).toISOString();
}

/** A subscription body as a consumer sends it. */
export function subBody(fake: Fake, over: Record<string, unknown> = {}): Record<string, unknown> {
  return {
    changeType: "created,updated,deleted",
    resource: "/me/events",
    notificationUrl: HOOK,
    lifecycleNotificationUrl: LIFECYCLE,
    clientState: "secret-client-state",
    expirationDateTime: inMinutes(fake, 4200),
    ...over,
  };
}
