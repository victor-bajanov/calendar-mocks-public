import { spawn, type ChildProcess } from "node:child_process";
import { readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import { parseServeArgs } from "../../src/server/cli.ts";
import { ALL_MODULES, DEFAULT_MODULES } from "../../src/server/default-modules.ts";

const root = fileURLToPath(new URL("../..", import.meta.url));

describe("parseServeArgs", () => {
  it("reads --port, with --host and --seed optional", () => {
    expect(parseServeArgs(["--port", "8788"])).toEqual({ port: 8788, host: "127.0.0.1", extras: false });
    expect(parseServeArgs(["--port=0", "--host", "::1", "--seed", "run-1"])).toEqual({
      port: 0,
      host: "::1",
      seed: "run-1",
      extras: false,
    });
  });

  it("takes --extras, a flag with no value", () => {
    expect(parseServeArgs(["--port", "1", "--extras"])).toEqual({ port: 1, host: "127.0.0.1", extras: true });
    expect(parseServeArgs(["--extras", "--port", "1"])).toEqual({ port: 1, host: "127.0.0.1", extras: true });
    expect(() => parseServeArgs(["--port", "1", "--extras=yes"])).toThrow(/--extras/);
  });

  it("needs a valid --port", () => {
    expect(() => parseServeArgs([])).toThrow(/--port/);
    for (const bad of ["x", "-1", "65536", "1.5", ""]) {
      expect(() => parseServeArgs(["--port", bad]), bad).toThrow(/--port/);
    }
  });

  it("takes --quirk-profile NAME", () => {
    expect(parseServeArgs(["--port", "1", "--quirk-profile", "hostile"])).toEqual({ port: 1, host: "127.0.0.1", extras: false, quirkProfile: "hostile" });
    expect(parseServeArgs(["--port", "1", "--quirk-profile=realistic"])).toMatchObject({ quirkProfile: "realistic" });
    expect(() => parseServeArgs(["--port", "1", "--quirk-profile"])).toThrow(/--quirk-profile needs a value/);
  });

  it("refuses unknown flags and a non-loopback host", () => {
    expect(() => parseServeArgs(["--port", "1", "--nope"])).toThrow(/--nope/);
    expect(() => parseServeArgs(["--port", "1", "--host", "0.0.0.0"])).toThrow(/loopback/);
  });
});

let child: ChildProcess | undefined;

afterEach(() => {
  child?.kill("SIGTERM");
  child = undefined;
});

describe("npm run serve", () => {
  it("is the package's serve script", () => {
    const pkg = JSON.parse(readFileSync(`${root}package.json`, "utf8")) as { scripts: Record<string, string> };
    expect(pkg.scripts.serve).toBe("node src/server/cli.ts");
  });

  async function start(args: string[]): Promise<string> {
    child = spawn(process.execPath, ["src/server/cli.ts", ...args], { cwd: root, stdio: ["ignore", "pipe", "pipe"] });
    const line = await new Promise<string>((resolve, reject) => {
      let out = "";
      let err = "";
      child!.stdout!.on("data", (c: Buffer) => {
        out += c.toString();
        const nl = out.indexOf("\n");
        if (nl !== -1) resolve(out.slice(0, nl));
      });
      child!.stderr!.on("data", (c: Buffer) => (err += c.toString()));
      child!.on("exit", (code) => reject(new Error(`exited ${code}: ${err}`)));
    });
    const ready = JSON.parse(line) as { event: string; origin: string };
    expect(ready.event).toBe("listening");
    expect(ready.origin).toMatch(/^http:\/\/127\.0\.0\.1:\d+$/);
    return ready.origin;
  }

  /** google.attendees wraps the calendar's routes and adds none of its own; quirk-profiles only defines profiles. */
  const withRoutes = (modules: readonly { name: string }[]): string[] =>
    modules.map((m) => m.name).filter((n) => n !== "google.attendees" && n !== "quirk-profiles").sort();

  async function servedModules(origin: string): Promise<string[]> {
    const res = await fetch(`${origin}/__fake/routes`);
    expect(res.status).toBe(200);
    const body = (await res.json()) as { routes: { module: string }[] };
    return [...new Set(body.routes.map((r) => r.module))].sort();
  }

  it("starts the server, prints its origin as one JSON line, and serves the control plane", async () => {
    const origin = await start(["--port", "0"]);
    const res = await fetch(`${origin}/__fake/clock`);
    expect(res.status).toBe(200);
  }, 15_000);

  it("mounts DEFAULT_MODULES with no flags, and ALL_MODULES with --extras", async () => {
    const defaults = await servedModules(await start(["--port", "0"]));
    expect(defaults).toEqual(withRoutes(DEFAULT_MODULES));
    child!.kill("SIGTERM");
    const all = await servedModules(await start(["--port", "0", "--extras"]));
    expect(all).toEqual(withRoutes(ALL_MODULES));
  }, 15_000);

  it("applies --quirk-profile before it reports listening, and refuses to start on an unknown one", async () => {
    const origin = await start(["--port", "0", "--quirk-profile", "hostile"]);
    const body = (await (await fetch(`${origin}/__fake/quirks`)).json()) as { profile: string; active: unknown[] };
    expect(body.profile).toBe("hostile");
    expect(body.active.length).toBeGreaterThan(0);
    child!.kill("SIGTERM");
    await expect(start(["--port", "0", "--quirk-profile", "nope"])).rejects.toThrow(/exited 2: serve: .*unknown profile "nope"/);
  }, 15_000);
});
