import { existsSync, readFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { describe, expect, it } from "vitest";

const root = fileURLToPath(new URL("..", import.meta.url));
const pkg = JSON.parse(readFileSync(`${root}package.json`, "utf8")) as {
  name: string;
  license: string;
  type: string;
  exports: Record<string, string>;
  scripts: Record<string, string>;
  devDependencies: Record<string, string>;
  dependencies?: Record<string, string>;
  engines: { node: string };
};

describe("package.json", () => {
  it("is named calendar-mocks", () => {
    expect(pkg.name).toBe("calendar-mocks");
  });

  it("is MIT licensed, with the licence text at the root", () => {
    expect(pkg.license).toBe("MIT");
    const text = readFileSync(`${root}LICENSE`, "utf8");
    expect(text).toMatch(/^MIT License/);
  });

  it("is an ES module package", () => {
    expect(pkg.type).toBe("module");
  });

  it("exports TypeScript source under src/ (no build step, no dist)", () => {
    const codeExports = Object.entries(pkg.exports).filter(
      ([key]) => key !== "./package.json",
    );
    expect(codeExports.length).toBeGreaterThan(0);
    for (const [, target] of codeExports) {
      expect(target).toMatch(/^\.\/src\/.+\.ts$/);
      expect(existsSync(`${root}${target.slice(2)}`)).toBe(true);
    }
  });

  it("has no install-time build hook", () => {
    for (const hook of ["prepare", "preinstall", "install", "postinstall"]) {
      expect(pkg.scripts).not.toHaveProperty(hook);
    }
  });

  it("pins every dependency to an exact version", () => {
    const all = { ...pkg.dependencies, ...pkg.devDependencies };
    for (const [dep, range] of Object.entries(all)) {
      expect(range, dep).toMatch(/^\d+\.\d+\.\d+$/);
    }
  });

  it("needs a Node that strips TypeScript types by default (22.18), and CI tests that floor", () => {
    expect(pkg.engines.node).toBe(">=22.18");
    const ci = readFileSync(`${root}.github/workflows/ci.yml`, "utf8");
    const matrix = /node: \[([^\]]*)\]/.exec(ci)?.[1]?.split(",").map((v) => v.trim().replace(/["']/g, ""));
    expect(matrix).toContain("22.18");
    expect(matrix).not.toContain("22");
  });
});
