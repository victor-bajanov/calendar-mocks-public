/**
 * Cloudflare Turnstile's server-side check, `POST
 * challenges.cloudflare.com/turnstile/v0/siteverify`, modelled on Cloudflare's
 * documented wire format (form, multipart or JSON body: `secret`, `response`,
 * `remoteip`, `idempotency_key`).
 *
 * Cloudflare's published test secrets work without a seed and ignore the
 * token: always-pass answers success for `hostname: "example.com"`,
 * always-fail `invalid-input-response`, the third `timeout-or-duplicate`;
 * every test-secret answer carries `metadata.result_with_testing_key`.
 *
 * Any other secret must be seeded (`turnstile: {secrets: [{secret,
 * hostname}]}`) and accepts only tokens minted for it through `POST
 * /__fake/turnstile/tokens` (`{secret, hostname?, action?, cdata?}`; the
 * hostname defaults to the secret's). A minted token verifies once, within
 * 300 s of minting; a retry with the same `idempotency_key` gets the first
 * answer again. The dummy token a test site key produces is refused by a
 * real secret, as Cloudflare refuses it.
 *
 * Every verification is journaled in the `turnstile` outbox.
 */

import { assertKnownFields, FakeHttpError, json } from "../../core/errors.ts";
import { defineModule, type ModuleContext } from "../../core/module.ts";
import { ALPHABETS } from "../../core/ids.ts";

export const TURNSTILE_HOST = "challenges.cloudflare.com";
export const TURNSTILE_DUMMY_TOKEN = "XXXX.DUMMY.TOKEN.XXXX";
export const TURNSTILE_TEST_SECRETS = {
  alwaysPass: "1x0000000000000000000000000000000AA",
  alwaysFail: "2x0000000000000000000000000000000AA",
  alreadySpent: "3x0000000000000000000000000000000AA",
} as const;

/** How long a minted token stays redeemable (Cloudflare: 300 s). */
export const TOKEN_TTL_MS = 300_000;
const MAX_TOKEN_LENGTH = 2048;
const FIELDS = ["secret", "response", "remoteip", "idempotency_key"] as const;
const WHERE = `POST ${TURNSTILE_HOST}/turnstile/v0/siteverify`;

type Answer = Record<string, string | boolean | string[] | Record<string, boolean>>;

interface Token {
  secret: string;
  hostname: string;
  action: string;
  cdata: string;
  mintedAtMs: number;
  /** Set on the first verification. */
  spent: { idempotencyKey: string | null; answer: Answer } | null;
}

interface Verification {
  atMs: number;
  secret: string | null;
  response: string | null;
  remoteip: string | null;
  idempotencyKey: string | null;
  success: boolean;
  errorCodes: string[];
}

interface TurnstileState {
  /** secret → default hostname. */
  secrets: Record<string, string>;
  tokens: Record<string, Token>;
  verifications: Verification[];
}

function isObject(v: unknown): v is Record<string, unknown> {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function optionalString(body: Record<string, unknown>, field: string, where: string): string | undefined {
  const v = body[field];
  if (v === undefined) return undefined;
  if (typeof v !== "string") throw new FakeHttpError(400, { error: "invalid_field", message: `${where}: ${field} must be a string` });
  return v;
}

async function readFields(request: Request): Promise<Record<string, unknown>> {
  const type = (request.headers.get("content-type") ?? "").toLowerCase();
  let fields: Record<string, unknown>;
  if (type.startsWith("application/json")) {
    try {
      fields = (await request.json()) as Record<string, unknown>;
    } catch {
      fields = {};
    }
    if (!isObject(fields)) fields = {};
  } else if (type.startsWith("multipart/form-data") || type.startsWith("application/x-www-form-urlencoded")) {
    fields = {};
    for (const [k, v] of await request.formData()) if (typeof v === "string") fields[k] = v;
  } else {
    fields = {};
  }
  assertKnownFields(fields, FIELDS, WHERE);
  return fields;
}

function setupTurnstile(ctx: ModuleContext): void {
  const slot = ctx.state<TurnstileState>("state", { init: () => ({ secrets: {}, tokens: {}, verifications: [] }) });

  const testing = { result_with_testing_key: true };
  const failure = (codes: string[], metadata?: Record<string, boolean>): Answer => ({
    success: false,
    "error-codes": codes,
    messages: [],
    ...(metadata ? { metadata } : {}),
  });
  const success = (hostname: string, action: string, cdata: string, challengeMs: number, metadata: Record<string, boolean>): Answer => ({
    success: true,
    "error-codes": [],
    challenge_ts: new Date(challengeMs).toISOString(),
    hostname,
    action,
    cdata,
    metadata,
  });

  const decide = (secret: string | undefined, response: string | undefined, idempotencyKey: string | undefined): Answer => {
    const state = slot.get();
    if (!secret) return failure(["missing-input-secret"]);
    const test = secret === TURNSTILE_TEST_SECRETS.alwaysPass || secret === TURNSTILE_TEST_SECRETS.alwaysFail || secret === TURNSTILE_TEST_SECRETS.alreadySpent;
    if (!test && !Object.hasOwn(state.secrets, secret)) return failure(["invalid-input-secret"]);
    if (!response) return failure(["missing-input-response"], test ? testing : undefined);
    if (secret === TURNSTILE_TEST_SECRETS.alwaysPass) return success("example.com", "", "", ctx.clock.now(), testing);
    if (secret === TURNSTILE_TEST_SECRETS.alwaysFail) return failure(["invalid-input-response"], testing);
    if (secret === TURNSTILE_TEST_SECRETS.alreadySpent) return failure(["timeout-or-duplicate"], testing);

    if (response.length > MAX_TOKEN_LENGTH || !Object.hasOwn(state.tokens, response)) return failure(["invalid-input-response"]);
    const token = state.tokens[response]!;
    if (token.secret !== secret) return failure(["invalid-input-response"]);
    if (token.spent) {
      if (idempotencyKey !== undefined && token.spent.idempotencyKey === idempotencyKey) return structuredClone(token.spent.answer);
      return failure(["timeout-or-duplicate"]);
    }
    const answer = ctx.clock.now() - token.mintedAtMs > TOKEN_TTL_MS
      ? failure(["timeout-or-duplicate"])
      : success(token.hostname, token.action, token.cdata, token.mintedAtMs, {});
    token.spent = { idempotencyKey: idempotencyKey ?? null, answer };
    return structuredClone(answer);
  };

  ctx.route({
    name: "siteverify",
    method: "POST",
    host: TURNSTILE_HOST,
    path: "/turnstile/v0/siteverify",
    handler: async ({ request }) => {
      const fields = await readFields(request);
      const str = (k: string) => (typeof fields[k] === "string" ? (fields[k] as string) : undefined);
      const secret = str("secret");
      const response = str("response");
      const idempotencyKey = str("idempotency_key");
      const answer = decide(secret, response, idempotencyKey);
      slot.get().verifications.push({
        atMs: ctx.clock.now(),
        secret: secret ?? null,
        response: response ?? null,
        remoteip: str("remoteip") ?? null,
        idempotencyKey: idempotencyKey ?? null,
        success: answer.success === true,
        errorCodes: [...(answer["error-codes"] as string[])],
      });
      return json(answer);
    },
  });

  ctx.seedSection("turnstile", (value) => {
    if (!isObject(value)) throw new Error("turnstile must be an object");
    for (const key of Object.keys(value)) if (key !== "secrets") throw new Error(`turnstile: unknown field ${JSON.stringify(key)}`);
    const secrets = value.secrets ?? [];
    if (!Array.isArray(secrets)) throw new Error("turnstile.secrets must be an array");
    const state = slot.get();
    return secrets.map((s, i) => {
      if (!isObject(s) || typeof s.secret !== "string" || s.secret === "" || typeof s.hostname !== "string" || s.hostname === "") {
        throw new Error(`turnstile.secrets[${i}] needs a non-empty secret and hostname`);
      }
      for (const key of Object.keys(s)) if (key !== "secret" && key !== "hostname") throw new Error(`turnstile.secrets[${i}]: unknown field ${JSON.stringify(key)}`);
      if (Object.values(TURNSTILE_TEST_SECRETS).includes(s.secret as never)) throw new Error(`turnstile.secrets[${i}] is a Cloudflare test secret; those need no seed`);
      if (Object.hasOwn(state.secrets, s.secret)) throw new Error(`turnstile secret ${s.secret} is already seeded`);
      state.secrets[s.secret] = s.hostname.toLowerCase();
      return { secret: s.secret, hostname: state.secrets[s.secret] };
    });
  });

  ctx.control({
    method: "POST",
    path: "/__fake/turnstile/tokens",
    handler: async ({ json: readBody }) => {
      const body = await readBody();
      if (!isObject(body)) throw new FakeHttpError(400, { error: "invalid_body", message: "body must be an object" });
      for (const key of Object.keys(body)) {
        if (!["secret", "hostname", "action", "cdata"].includes(key)) {
          throw new FakeHttpError(400, { error: "invalid_body", message: `unknown field ${JSON.stringify(key)}` });
        }
      }
      const where = "turnstile token";
      const secret = optionalString(body, "secret", where);
      const state = slot.get();
      if (secret === undefined || !Object.hasOwn(state.secrets, secret)) {
        throw new FakeHttpError(400, { error: "unknown_secret", message: "secret must be one seeded under turnstile.secrets" });
      }
      const token = ctx.ids.token("turnstile.token", { length: 120, alphabet: ALPHABETS.base64url, prefix: "0." });
      const minted: Token = {
        secret,
        hostname: (optionalString(body, "hostname", where) ?? state.secrets[secret]!).toLowerCase(),
        action: optionalString(body, "action", where) ?? "",
        cdata: optionalString(body, "cdata", where) ?? "",
        mintedAtMs: ctx.clock.now(),
        spent: null,
      };
      state.tokens[token] = minted;
      return json({ token, hostname: minted.hostname, action: minted.action, cdata: minted.cdata, expiresAtMs: minted.mintedAtMs + TOKEN_TTL_MS });
    },
  });

  ctx.outbox("turnstile", () => structuredClone(slot.get().verifications));
}

/** The Turnstile siteverify module. Optional: mount it alongside the provider modules. */
export const turnstile = defineModule({ name: "turnstile", setup: setupTurnstile });
