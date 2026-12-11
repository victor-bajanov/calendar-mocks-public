#!/usr/bin/env node
/**
 * Scrub a raw capture directory into recordings.
 *
 *   npm run scrub -- --in <raw dir> --out <recordings dir> [--terms <file>]
 *
 * Reads every `*.json` under --in (recursively, in path order, as one capture
 * set), scrubs them with one shared mapping, and writes
 * `<out>/<provider>/<endpoint>/<nnnn>.json`. Refuses to overwrite a file, to
 * write inside --in, or to write anything if one capture is malformed.
 * `--terms` names a file of consumer vocabulary, one term per line (`#`
 * comments), replaced wherever it appears.
 */

import { existsSync, mkdirSync, readFileSync, readdirSync, realpathSync, writeFileSync } from "node:fs";
import { join, relative, resolve, sep } from "node:path";
import { fileURLToPath } from "node:url";
import { parseExchange, type Exchange } from "./capture.ts";
import { scrubCaptureSet } from "./scrub.ts";

const USAGE = "usage: scrub --in <raw capture dir> --out <recordings dir> [--terms <file>]";

class UsageError extends Error {}

function parseArgs(argv: string[]): { in: string; out: string; terms?: string } {
  const args: Record<string, string> = {};
  for (let i = 0; i < argv.length; i += 2) {
    const flag = argv[i]!;
    const value = argv[i + 1];
    if (!["--in", "--out", "--terms"].includes(flag) || value === undefined) {
      throw new UsageError(USAGE);
    }
    args[flag.slice(2)] = value;
  }
  if (!args.in || !args.out) throw new UsageError(USAGE);
  return args.terms ? { in: args.in, out: args.out, terms: args.terms } : { in: args.in, out: args.out };
}

function captureFiles(dir: string): string[] {
  const out: string[] = [];
  for (const entry of readdirSync(dir, { withFileTypes: true })) {
    const p = join(dir, entry.name);
    if (entry.isDirectory()) out.push(...captureFiles(p));
    else if (entry.isFile() && entry.name.endsWith(".json")) out.push(p);
  }
  return out;
}

function readTerms(path: string): string[] {
  return readFileSync(path, "utf8")
    .split(/\r?\n/)
    .map((l) => l.trim())
    .filter((l) => l !== "" && !l.startsWith("#"));
}

export function main(argv: string[]): number {
  let opts: ReturnType<typeof parseArgs>;
  try {
    opts = parseArgs(argv);
  } catch (e) {
    process.stderr.write(`${(e as Error).message}\n`);
    return 2;
  }
  const inDir = resolve(opts.in);
  const outDir = resolve(opts.out);
  if (outDir === inDir || outDir.startsWith(inDir + sep)) {
    process.stderr.write(`scrub: --out ${outDir} is inside the raw capture --in\n`);
    return 1;
  }
  const files = captureFiles(inDir).sort((a, b) =>
    relative(inDir, a) < relative(inDir, b) ? -1 : 1,
  );
  const exchanges: Exchange[] = [];
  for (const f of files) {
    try {
      exchanges.push(parseExchange(JSON.parse(readFileSync(f, "utf8"))));
    } catch (e) {
      process.stderr.write(`scrub: ${relative(inDir, f).split(sep).join("/")}: ${(e as Error).message}\n`);
      return 1;
    }
  }
  let scrubbed: ReturnType<typeof scrubCaptureSet>;
  try {
    scrubbed = scrubCaptureSet(exchanges, opts.terms ? { terms: readTerms(opts.terms) } : {});
  } catch (e) {
    process.stderr.write(`scrub: ${(e as Error).message}\n`);
    return 1;
  }
  const counts = new Map<string, number>();
  const writes = scrubbed.map((s) => {
    const dir = join(outDir, s.provider, s.endpoint);
    const n = (counts.get(dir) ?? 0) + 1;
    counts.set(dir, n);
    return { dir, path: join(dir, `${String(n).padStart(4, "0")}.json`), exchange: s.exchange };
  });
  // Every output must still be a valid capture before anything is written.
  for (const w of writes) {
    try {
      parseExchange(JSON.parse(JSON.stringify(w.exchange)));
    } catch (e) {
      process.stderr.write(`scrub: ${w.path}: scrubbed output is not a valid capture: ${(e as Error).message}\n`);
      return 1;
    }
  }
  const clash = writes.find((w) => existsSync(w.path));
  if (clash) {
    process.stderr.write(`scrub: ${clash.path} exists; refusing to overwrite a recording\n`);
    return 1;
  }
  for (const w of writes) {
    mkdirSync(w.dir, { recursive: true });
    writeFileSync(w.path, `${JSON.stringify(w.exchange, null, 2)}\n`);
  }
  process.stdout.write(`scrub: ${writes.length} exchanges -> ${outDir}\n`);
  return 0;
}

if (process.argv[1] && realpathSync(process.argv[1]) === realpathSync(fileURLToPath(import.meta.url))) {
  process.exitCode = main(process.argv.slice(2));
}
