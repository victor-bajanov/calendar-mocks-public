import { createFake, defineModule, mailboxes, type Fake, type Mailboxes } from "../../../src/index.ts";
import { googleOAuth } from "../../../src/google/oauth/index.ts";
import { gmail } from "../../../src/google/gmail/index.ts";

export const START = Date.UTC(2026, 0, 6, 10);
export const BASE = "https://gmail.googleapis.com/gmail/v1/users/me";
export const SCOPE = (s: string) => `https://www.googleapis.com/auth/${s}`;
export const GMAIL_SEND = SCOPE("gmail.send");
export const GMAIL_READONLY = SCOPE("gmail.readonly");
export const GMAIL_METADATA = SCOPE("gmail.metadata");
export const GMAIL_SETTINGS = SCOPE("gmail.settings.basic");
export const ALL = [GMAIL_SEND, GMAIL_READONLY, GMAIL_SETTINGS];

export const ANN = "ann@example.test";
export const BOB = "bob@example.test";
export const MEG = "meg@example.test"; // a Microsoft account

export async function control(fake: Fake, method: string, path: string, body?: unknown): Promise<Response> {
  return fake.handle(
    new Request(`http://127.0.0.1${path}`, {
      method,
      ...(body === undefined ? {} : { body: JSON.stringify(body), headers: { "content-type": "application/json" } }),
    }),
    { allowControl: true },
  );
}

export async function seed(fake: Fake, body: unknown): Promise<Response> {
  const res = await control(fake, "POST", "/__fake/seed", body);
  if (res.status !== 200) throw new Error(`seed failed ${res.status}: ${await res.text()}`);
  return res;
}

export interface World {
  fake: Fake;
  mail: Mailboxes;
}

/** A fake with OAuth + Gmail, Google accounts Ann and Bob, a Microsoft account Meg. */
export async function setup(extraSeed: Record<string, unknown> = {}, opts: { realNow?: () => number } = {}): Promise<World> {
  let mail: Mailboxes | undefined;
  const probe = defineModule({ name: "probe", setup: (ctx) => void (mail = mailboxes(ctx)) });
  const fake = createFake({ seed: "g3", clock: { realNow: opts.realNow ?? (() => START), startAt: START }, modules: [googleOAuth, gmail, probe] });
  await seed(fake, {
    accounts: [{ provider: "microsoft", address: MEG }],
    googleOAuth: {
      clients: [{ clientId: "c", clientSecret: "s", type: "installed" }],
      accounts: [
        { email: ANN, name: "Ann Example", aliases: ["ann.alias@example.test"] },
        { email: BOB, name: "Bob Example" },
      ],
    },
    ...extraSeed,
  });
  return { fake, mail: mail! };
}

export async function token(fake: Fake, address: string, scopes: string[] = ALL): Promise<string> {
  const res = await control(fake, "POST", "/__fake/google/oauth/grants", { address, clientId: "c", scopes });
  if (res.status !== 200) throw new Error(`grant failed ${res.status}: ${await res.text()}`);
  return ((await res.json()) as { access_token: string }).access_token;
}

export function b64url(text: string): string {
  return Buffer.from(text, "utf8").toString("base64url");
}

export function unb64url(data: string): string {
  return Buffer.from(data, "base64url").toString("utf8");
}

export function auth(t: string, init: RequestInit = {}): RequestInit {
  return { ...init, headers: { authorization: `Bearer ${t}`, ...(init.headers as Record<string, string> | undefined) } };
}

export async function send(fake: Fake, t: string, raw: string, extra: Record<string, unknown> = {}): Promise<Response> {
  return fake.fetch(`${BASE}/messages/send`, auth(t, { method: "POST", headers: { "content-type": "application/json" }, body: JSON.stringify({ raw: b64url(raw), ...extra }) }));
}

export async function sendOk(fake: Fake, t: string, raw: string): Promise<{ id: string; threadId: string; labelIds: string[] }> {
  const res = await send(fake, t, raw);
  if (res.status !== 200) throw new Error(`send failed ${res.status}: ${await res.text()}`);
  return (await res.json()) as { id: string; threadId: string; labelIds: string[] };
}

export async function list(fake: Fake, t: string, params: Record<string, string> = {}): Promise<Response> {
  const u = new URL(`${BASE}/messages`);
  for (const [k, v] of Object.entries(params)) u.searchParams.set(k, v);
  return fake.fetch(u.toString(), auth(t));
}

export async function listIds(fake: Fake, t: string, q: string): Promise<string[]> {
  const res = await list(fake, t, { q });
  if (res.status !== 200) throw new Error(`list failed ${res.status}: ${await res.text()}`);
  const body = (await res.json()) as { messages?: { id: string }[] };
  return (body.messages ?? []).map((m) => m.id);
}

export async function getMessage(fake: Fake, t: string, id: string, format = "full"): Promise<Record<string, any>> {
  const res = await fake.fetch(`${BASE}/messages/${id}?format=${format}`, auth(t));
  if (res.status !== 200) throw new Error(`get failed ${res.status}: ${await res.text()}`);
  return (await res.json()) as Record<string, any>;
}

/** A message shaped like a typical notification sender's: text + HTML alternative, UTF-8, CRLF. */
export function alternative(opts: { from?: string; to: string; subject: string; text: string; html: string; extraHeaders?: string[] }): string {
  return [
    ...(opts.from === undefined ? [] : [`From: ${opts.from}`]),
    `To: ${opts.to}`,
    `Subject: ${opts.subject}`,
    ...(opts.extraHeaders ?? []),
    "MIME-Version: 1.0",
    'Content-Type: multipart/alternative; boundary="alt1"',
    "",
    "--alt1",
    'Content-Type: text/plain; charset="UTF-8"',
    "",
    opts.text,
    "--alt1",
    'Content-Type: text/html; charset="UTF-8"',
    "",
    opts.html,
    "--alt1--",
  ].join("\r\n");
}

export const ICS = ["BEGIN:VCALENDAR", "VERSION:2.0", "METHOD:REQUEST", "BEGIN:VEVENT", "UID:evt-1@example.test", "SUMMARY:Planning", "END:VEVENT", "END:VCALENDAR"].join("\r\n");

/** multipart/mixed: the alternative body, then an ICS attachment (base64, folded at 76). */
export function withIcs(opts: { from?: string; to: string; subject: string }): string {
  const b64 = Buffer.from(ICS, "utf8").toString("base64");
  const folded = b64.match(/.{1,76}/g)!.join("\r\n");
  return [
    ...(opts.from === undefined ? [] : [`From: ${opts.from}`]),
    `To: ${opts.to}`,
    `Subject: ${opts.subject}`,
    "MIME-Version: 1.0",
    'Content-Type: multipart/mixed; boundary="mix1"',
    "",
    "--mix1",
    'Content-Type: multipart/alternative; boundary="alt1"',
    "",
    "--alt1",
    'Content-Type: text/plain; charset="UTF-8"',
    "",
    "See the invite.",
    "--alt1",
    'Content-Type: text/html; charset="UTF-8"',
    "",
    "<p>See the invite.</p>",
    "--alt1--",
    "--mix1",
    'Content-Type: text/calendar; method=REQUEST; name="invite.ics"',
    'Content-Disposition: attachment; filename="invite.ics"',
    "Content-Transfer-Encoding: base64",
    "",
    folded,
    "--mix1--",
  ].join("\r\n");
}
