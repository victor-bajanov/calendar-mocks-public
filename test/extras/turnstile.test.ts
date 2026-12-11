import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";
import { createFake, type Fake } from "../../src/index.ts";
import { TURNSTILE_DUMMY_TOKEN, TURNSTILE_TEST_SECRETS, turnstile } from "../../src/extras/turnstile/index.ts";

const SITEVERIFY = "https://challenges.cloudflare.com/turnstile/v0/siteverify";
const START = Date.UTC(2026, 0, 6, 10);
const SECRET = "0x4-fake-secret-for-tests";

async function control(fake: Fake, method: string, path: string, body?: unknown): Promise<Response> {
  return fake.handle(
    new Request(`http://127.0.0.1${path}`, {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );
}

async function setup(): Promise<Fake> {
  const fake = createFake({ seed: "t1", clock: { realNow: () => START, startAt: START }, modules: [turnstile] });
  const res = await control(fake, "POST", "/__fake/seed", { turnstile: { secrets: [{ secret: SECRET, hostname: "book.example.test" }] } });
  expect(res.status).toBe(200);
  return fake;
}

async function mint(fake: Fake, body: Record<string, unknown> = {}): Promise<string> {
  const res = await control(fake, "POST", "/__fake/turnstile/tokens", { secret: SECRET, ...body });
  expect(res.status).toBe(200);
  return ((await res.json()) as { token: string }).token;
}

function formVerify(fake: Fake, fields: Record<string, string>): Promise<Response> {
  const form = new FormData();
  for (const [k, v] of Object.entries(fields)) form.append(k, v);
  return fake.fetch(SITEVERIFY, { method: "POST", body: form });
}

async function verify(fake: Fake, fields: Record<string, string>): Promise<Record<string, unknown>> {
  const res = await formVerify(fake, fields);
  expect(res.status).toBe(200);
  return (await res.json()) as Record<string, unknown>;
}

describe("Turnstile siteverify", () => {
  it("passes the dummy token under the always-pass test secret, flagged as a testing result", async () => {
    const fake = await setup();
    const body = await verify(fake, { secret: TURNSTILE_TEST_SECRETS.alwaysPass, response: TURNSTILE_DUMMY_TOKEN, remoteip: "203.0.113.9" });
    expect(body).toEqual({
      success: true,
      "error-codes": [],
      challenge_ts: new Date(START).toISOString(),
      hostname: "example.com",
      action: "",
      cdata: "",
      metadata: { result_with_testing_key: true },
    });
  });

  it("documents Cloudflare's test secrets and dummy token", () => {
    expect(TURNSTILE_TEST_SECRETS).toEqual({
      alwaysPass: "1x0000000000000000000000000000000AA",
      alwaysFail: "2x0000000000000000000000000000000AA",
      alreadySpent: "3x0000000000000000000000000000000AA",
    });
    expect(TURNSTILE_DUMMY_TOKEN).toBe("XXXX.DUMMY.TOKEN.XXXX");
  });

  it("fails under the always-fail test secret and reports a spent token under the third", async () => {
    const fake = await setup();
    expect(await verify(fake, { secret: TURNSTILE_TEST_SECRETS.alwaysFail, response: TURNSTILE_DUMMY_TOKEN })).toEqual({
      success: false,
      "error-codes": ["invalid-input-response"],
      messages: [],
      metadata: { result_with_testing_key: true },
    });
    expect(await verify(fake, { secret: TURNSTILE_TEST_SECRETS.alreadySpent, response: TURNSTILE_DUMMY_TOKEN })).toMatchObject({
      success: false,
      "error-codes": ["timeout-or-duplicate"],
    });
  });

  it("accepts a JSON body too", async () => {
    const fake = await setup();
    const res = await fake.fetch(SITEVERIFY, {
      method: "POST",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ secret: TURNSTILE_TEST_SECRETS.alwaysPass, response: TURNSTILE_DUMMY_TOKEN }),
    });
    expect(await res.json()).toMatchObject({ success: true });
  });

  it("accepts a url-encoded body", async () => {
    const fake = await setup();
    const res = await fake.fetch(SITEVERIFY, {
      method: "POST",
      headers: { "content-type": "application/x-www-form-urlencoded" },
      body: new URLSearchParams({ secret: TURNSTILE_TEST_SECRETS.alwaysPass, response: TURNSTILE_DUMMY_TOKEN }).toString(),
    });
    expect(await res.json()).toMatchObject({ success: true });
  });

  it("verifies a minted token once, with the hostname, action and cdata it was minted for", async () => {
    const fake = await setup();
    const token = await mint(fake, { action: "book", cdata: "page-7" });
    expect(await verify(fake, { secret: SECRET, response: token })).toEqual({
      success: true,
      "error-codes": [],
      challenge_ts: new Date(START).toISOString(),
      hostname: "book.example.test",
      action: "book",
      cdata: "page-7",
      metadata: {},
    });
    expect(await verify(fake, { secret: SECRET, response: token })).toEqual({
      success: false,
      "error-codes": ["timeout-or-duplicate"],
      messages: [],
    });
  });

  it("lets a mint override the hostname the challenge was solved on", async () => {
    const fake = await setup();
    const token = await mint(fake, { hostname: "elsewhere.example.test" });
    expect(await verify(fake, { secret: SECRET, response: token })).toMatchObject({ success: true, hostname: "elsewhere.example.test" });
  });

  it("refuses the dummy token, a token minted for another secret, and an expired token under a real secret", async () => {
    const fake = await setup();
    await control(fake, "POST", "/__fake/seed", { turnstile: { secrets: [{ secret: "0x4other", hostname: "o.example.test" }] } });
    expect(await verify(fake, { secret: SECRET, response: TURNSTILE_DUMMY_TOKEN })).toMatchObject({ success: false, "error-codes": ["invalid-input-response"] });
    const other = await mint(fake, { secret: "0x4other" });
    expect(await verify(fake, { secret: SECRET, response: other })).toMatchObject({ success: false, "error-codes": ["invalid-input-response"] });
    const old = await mint(fake);
    await control(fake, "POST", "/__fake/clock", { advanceMs: 301_000 });
    expect(await verify(fake, { secret: SECRET, response: old })).toMatchObject({ success: false, "error-codes": ["timeout-or-duplicate"] });
  });

  it("names a missing or unknown secret and a missing response", async () => {
    const fake = await setup();
    expect(await verify(fake, { response: "x" })).toMatchObject({ success: false, "error-codes": ["missing-input-secret"] });
    expect(await verify(fake, { secret: "0x4nope", response: "x" })).toMatchObject({ success: false, "error-codes": ["invalid-input-secret"] });
    expect(await verify(fake, { secret: SECRET })).toMatchObject({ success: false, "error-codes": ["missing-input-response"] });
  });

  it("answers a retry with the same idempotency key as the first call, and a new key as a duplicate", async () => {
    const fake = await setup();
    const token = await mint(fake);
    const key = "6d5f1f8e-3b1a-4c2e-9f00-000000000001";
    const first = await verify(fake, { secret: SECRET, response: token, idempotency_key: key });
    expect(first).toMatchObject({ success: true });
    expect(await verify(fake, { secret: SECRET, response: token, idempotency_key: key })).toEqual(first);
    expect(await verify(fake, { secret: SECRET, response: token, idempotency_key: "6d5f1f8e-3b1a-4c2e-9f00-000000000002" })).toMatchObject({
      success: false,
      "error-codes": ["timeout-or-duplicate"],
    });
  });

  it("refuses an unmodelled body field loudly", async () => {
    const fake = await setup();
    const res = await formVerify(fake, { secret: SECRET, response: "x", surprise: "1" });
    expect(res.status).toBe(501);
    expect(await res.json()).toMatchObject({ error: "fake_unimplemented", field: "surprise" });
  });

  it("refuses a mint for an unknown secret", async () => {
    const fake = await setup();
    const res = await control(fake, "POST", "/__fake/turnstile/tokens", { secret: "0x4nope" });
    expect(res.status).toBe(400);
    expect(await res.json()).toMatchObject({ error: "unknown_secret" });
  });

  it("journals each verification in the turnstile outbox", async () => {
    const fake = await setup();
    await verify(fake, { secret: TURNSTILE_TEST_SECRETS.alwaysFail, response: TURNSTILE_DUMMY_TOKEN, remoteip: "203.0.113.9" });
    const res = await control(fake, "GET", "/__fake/outbox?source=turnstile");
    const { outboxes } = (await res.json()) as { outboxes: { turnstile: unknown[] } };
    expect(outboxes.turnstile).toEqual([
      {
        atMs: START,
        secret: TURNSTILE_TEST_SECRETS.alwaysFail,
        response: TURNSTILE_DUMMY_TOKEN,
        remoteip: "203.0.113.9",
        idempotencyKey: null,
        success: false,
        errorCodes: ["invalid-input-response"],
      },
    ]);
  });

  it("is exported from the package entry point", () => {
    expect(pkg.turnstile).toBe(turnstile);
    expect(pkg.TURNSTILE_DUMMY_TOKEN).toBe(TURNSTILE_DUMMY_TOKEN);
  });
});
