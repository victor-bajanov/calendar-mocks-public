/**
 * Shared fixtures for the Graph mail tests: a seeded fake with Entra and the
 * mail module, a token per account, and a plain-fetch Graph client. Not a
 * test file (vitest only collects `*.test.ts`).
 */

import { expect } from "vitest";
import type { Fake, FakeModule } from "../../../src/index.ts";
import { createEntraModule, entra } from "../../../src/microsoft/entra/index.ts";
import { graphMail } from "../../../src/microsoft/graph-mail/index.ts";
import { BASE_SEED, control, makeFake, signIn } from "../entra/helpers.ts";

export { control };

export const V1 = "https://graph.microsoft.com/v1.0";
export const ALICE = "alice@contoso.test";
export const BOB = "bob@fabrikam.test";
export const CAROL = "carol@outlook.test";
export const DAVE = "dave@contoso.test";

export const MAIL_SEED = {
  ...BASE_SEED,
  accounts: [
    ...BASE_SEED.accounts,
    { provider: "microsoft", address: DAVE, tenant: BASE_SEED.tenants[0]!.id, displayName: "Dave Example" },
  ],
};

export async function mailFake(
  extra: Record<string, unknown> = {},
  options: { modules?: FakeModule[] } = {},
): Promise<Fake> {
  return makeFake({ ...MAIL_SEED, ...extra }, { modules: options.modules ?? [entra, graphMail], seedName: "graph-mail-test" });
}

/** A fake whose Entra also grants the `.Shared` read permissions. */
export function sharedModules(): FakeModule[] {
  return [createEntraModule({ graphPermissions: ["Mail.Read.Shared", "Mail.ReadWrite.Shared"] }), graphMail];
}

export async function tokenFor(fake: Fake, address: string, scopes: string[] = ["Mail.Send", "Mail.Read"]): Promise<string> {
  const scope = ["openid", "profile", "email", "offline_access", ...scopes.map((s) => `https://graph.microsoft.com/${s}`)].join(" ");
  return (await signIn(fake, address, { scope })).access_token;
}

export interface GraphResult {
  status: number;
  headers: Headers;
  text: string;
  body: any;
}

export async function graph(
  fake: Fake,
  method: string,
  pathOrUrl: string,
  options: { token?: string; body?: unknown; rawBody?: string; headers?: Record<string, string>; query?: Record<string, string>; linkBase?: string } = {},
): Promise<GraphResult> {
  const u = new URL(pathOrUrl.startsWith("https://") ? pathOrUrl : `${V1}${pathOrUrl}`);
  for (const [k, v] of Object.entries(options.query ?? {})) u.searchParams.set(k, v);
  const headers: Record<string, string> = { ...(options.headers ?? {}) };
  if (options.token !== undefined) headers.authorization = `Bearer ${options.token}`;
  let body: string | undefined;
  if (options.rawBody !== undefined) body = options.rawBody;
  else if (options.body !== undefined) {
    body = JSON.stringify(options.body);
    headers["content-type"] ??= "application/json";
  }
  const res = await fake.handle(new Request(u, { method, headers, ...(body === undefined ? {} : { body }) }), {
    caller: "test",
    ...(options.linkBase ? { linkBase: options.linkBase } : {}),
  });
  const text = await res.text();
  let parsed: any = null;
  try {
    parsed = text === "" ? null : JSON.parse(text);
  } catch {
    parsed = text;
  }
  return { status: res.status, headers: res.headers, text, body: parsed };
}

/** A minimal sendMail message to `to`. */
export function message(to: string | string[], over: Record<string, unknown> = {}): Record<string, unknown> {
  return {
    subject: "Hello",
    body: { contentType: "HTML", content: "<p>Hi <a href=\"https://example.com/x?t=1\">there</a></p>" },
    toRecipients: (Array.isArray(to) ? to : [to]).map((address) => ({ emailAddress: { address } })),
    ...over,
  };
}

export async function send(fake: Fake, token: string, msg: Record<string, unknown>, extra: Record<string, unknown> = {}, path = "/me/sendMail") {
  return graph(fake, "POST", path, { token, body: { message: msg, ...extra } });
}

export async function advance(fake: Fake, ms: number): Promise<void> {
  const res = await control(fake, "POST", "/clock", { advanceMs: ms });
  if (res.status !== 200) throw new Error(`clock: ${JSON.stringify(res.body)}`);
}

export function graphErrorBody(code: string, message: RegExp | string = /.*/) {
  return {
    error: {
      code,
      message: typeof message === "string" ? message : expect.stringMatching(message),
      innerError: expect.any(Object),
    },
  };
}
