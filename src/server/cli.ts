/**
 * `npm run serve -- --port N [--host 127.0.0.1] [--seed S] [--extras] [--quirk-profile P]`: the standalone
 * server on a loopback port, for clients that aren't Node. Prints one JSON
 * line, `{"event":"listening","origin":…}`, once it's ready, and stops on
 * SIGINT or SIGTERM.
 *
 * It mounts DEFAULT_MODULES (every provider module), or ALL_MODULES (those
 * plus the SMTP2GO and Turnstile extras) with `--extras`. `--quirk-profile P` applies a named quirk
 * profile (`realistic`, `hostile`; see src/profiles) before it reports listening; an unknown one, or one
 * naming a quirk no mounted module defines, stops it with exit code 2. The fake it serves has no outbound transport,
 * so anything it would call out to (webhook deliveries) fails closed; a host
 * that needs those calls embeds `serve()` with its own `createFake`.
 */

import { realpathSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { isLoopbackHost } from "../core/control.ts";
import { createFake } from "../core/fake.ts";
import { applyQuirkProfile } from "../profiles/module.ts";
import { ALL_MODULES, DEFAULT_MODULES } from "./default-modules.ts";
import { serve } from "./serve.ts";

export interface ServeArgs {
  port: number;
  host: string;
  seed?: string;
  /** Also mount the extras (EXTRA_MODULES). */
  extras: boolean;
  /** A named quirk profile to apply at start. */
  quirkProfile?: string;
}

export function parseServeArgs(argv: readonly string[]): ServeArgs {
  const values: Record<string, string> = {};
  let extras = false;
  for (let i = 0; i < argv.length; i++) {
    const arg = argv[i]!;
    if (arg === "--extras") {
      extras = true;
      continue;
    }
    const m = /^--(port|host|seed|quirk-profile)(?:=(.*))?$/.exec(arg);
    if (!m) throw new Error(`unknown argument ${arg} (usage: serve --port N [--host H] [--seed S] [--extras] [--quirk-profile P])`);
    const value = m[2] ?? argv[++i];
    if (value === undefined) throw new Error(`--${m[1]} needs a value`);
    values[m[1]!] = value;
  }
  const portText = values.port;
  if (portText === undefined || !/^\d{1,5}$/.test(portText) || Number(portText) > 65535) {
    throw new Error("--port N is required: an integer from 0 (ephemeral) to 65535");
  }
  const host = values.host ?? "127.0.0.1";
  if (!isLoopbackHost(host)) throw new Error(`--host ${host}: the fake serves loopback only`);
  return {
    port: Number(portText),
    host,
    ...(values.seed === undefined ? {} : { seed: values.seed }),
    extras,
    ...(values["quirk-profile"] === undefined ? {} : { quirkProfile: values["quirk-profile"] }),
  };
}

export async function main(argv: readonly string[]): Promise<void> {
  const args = parseServeArgs(argv);
  const fake = createFake({ modules: args.extras ? ALL_MODULES : DEFAULT_MODULES, ...(args.seed === undefined ? {} : { seed: args.seed }) });
  if (args.quirkProfile !== undefined) await applyQuirkProfile(fake, args.quirkProfile);
  const server = await serve({ fake, port: args.port, host: args.host });
  process.stdout.write(`${JSON.stringify({ event: "listening", origin: server.origin })}\n`);
  const stop = (): void => {
    void server.close().then(() => process.exit(0));
  };
  process.once("SIGINT", stop);
  process.once("SIGTERM", stop);
}

const invoked = process.argv[1] !== undefined && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url));
if (invoked) {
  main(process.argv.slice(2)).catch((err: unknown) => {
    process.stderr.write(`serve: ${err instanceof Error ? err.message : String(err)}\n`);
    process.exit(2);
  });
}
