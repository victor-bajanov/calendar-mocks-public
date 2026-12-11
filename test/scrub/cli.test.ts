import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { afterEach, describe, expect, it } from "vitest";
import { ALICE, GEVT, XPROP } from "./fixtures.ts";

const root = fileURLToPath(new URL("../..", import.meta.url));
const cli = join(root, "src/scrub/cli.ts");

const dirs: string[] = [];
function tmp(): string {
  const d = mkdtempSync(join(tmpdir(), "scrub-cli-"));
  dirs.push(d);
  return d;
}
afterEach(() => {
  for (const d of dirs.splice(0)) rmSync(d, { recursive: true, force: true });
});

function run(...args: string[]) {
  return spawnSync(process.execPath, [cli, ...args], { encoding: "utf8" });
}

function capture(url: string, body: unknown) {
  return JSON.stringify({
    format: "calendar-mocks/exchange/v1",
    request: { method: "GET", url, headers: { authorization: "Bearer abc.def" }, body: null },
    response: {
      status: 200,
      headers: { "content-type": "application/json" },
      body: { text: JSON.stringify(body) },
    },
  });
}

function writeRaw(dir: string): void {
  const gcal = "https://www.googleapis.com/calendar/v3/calendars";
  writeFileSync(
    join(dir, "0002-get.json"),
    capture(`${gcal}/primary/events/${GEVT}`, { id: GEVT, organizer: { email: ALICE } }),
  );
  writeFileSync(
    join(dir, "0001-list.json"),
    capture(`${gcal}/${encodeURIComponent(ALICE)}/events`, {
      items: [{ id: GEVT, extendedProperties: { shared: { [XPROP]: "1" } } }],
    }),
  );
}

describe("scrub CLI", () => {
  it("writes one scrubbed recording per exchange, in capture-name order", () => {
    const raw = tmp();
    const out = join(tmp(), "recordings");
    writeRaw(raw);
    const termsFile = join(tmp(), "terms.txt");
    writeFileSync(termsFile, `# consumer vocabulary\n${XPROP}\n`);
    const r = run("--in", raw, "--out", out, "--terms", termsFile);
    expect(r.stderr).toBe("");
    expect(r.status).toBe(0);
    expect(r.stdout).toMatch(/2 exchanges/);
    const list = join(out, "google/get_calendar_v3_calendars_id_events/0001.json");
    const get = join(out, "google/get_calendar_v3_calendars_primary_events_id/0001.json");
    expect(existsSync(list)).toBe(true);
    expect(existsSync(get)).toBe(true);
    const listed = JSON.parse(readFileSync(list, "utf8"));
    expect(listed.format).toBe("calendar-mocks/exchange/v1");
    expect(listed.request.url).toContain("user-0001%40calendar-mocks.test");
    expect(listed.request.headers.authorization).toBe("Bearer tok-access-0001");
    expect(listed.response.body.json.items[0].id).toBe("gevt-0001");
    const fetched = JSON.parse(readFileSync(get, "utf8"));
    expect(fetched.response.body.json).toEqual({
      id: "gevt-0001",
      organizer: { email: "user-0001@calendar-mocks.test" },
    });
    const all = readFileSync(list, "utf8") + readFileSync(get, "utf8");
    expect(all).not.toMatch(/acme/i);
    expect(all.endsWith("\n")).toBe(true);
  });

  it("refuses to overwrite an existing recording", () => {
    const raw = tmp();
    const out = tmp();
    writeRaw(raw);
    expect(run("--in", raw, "--out", out).status).toBe(0);
    const again = run("--in", raw, "--out", out);
    expect(again.status).toBe(1);
    expect(again.stderr).toMatch(/exists/);
  });

  it("refuses an output directory inside the raw capture", () => {
    const raw = tmp();
    writeRaw(raw);
    const r = run("--in", raw, "--out", join(raw, "scrubbed"));
    expect(r.status).toBe(1);
    expect(r.stderr).toMatch(/inside/);
  });

  it("names the malformed capture file and writes nothing", () => {
    const raw = tmp();
    const out = join(tmp(), "out");
    writeRaw(raw);
    mkdirSync(join(raw, "nested"));
    writeFileSync(join(raw, "nested", "bad.json"), '{"format": "nope"}');
    const r = run("--in", raw, "--out", out);
    expect(r.status).toBe(1);
    expect(r.stderr).toMatch(/nested\/bad\.json/);
    expect(existsSync(out) ? readdirSync(out) : []).toEqual([]);
  });

  it("prints usage on missing arguments", () => {
    const r = run("--in");
    expect(r.status).toBe(2);
    expect(r.stderr).toMatch(/usage/i);
  });
});
