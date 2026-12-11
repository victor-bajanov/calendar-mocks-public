import { describe, expect, it } from "vitest";
import { name } from "../src/index.ts";
import * as viaPackage from "calendar-mocks";
import pkg from "../package.json" with { type: "json" };

describe("calendar-mocks entry point", () => {
  it("names the package as package.json does", () => {
    expect(name).toBe(pkg.name);
  });

  it("resolves through the package's own exports map", () => {
    expect(viaPackage.name).toBe("calendar-mocks");
  });

  it("exposes the core a provider module builds on", () => {
    for (const fn of ["createFake", "defineModule", "assertKnownFields", "json"] as const) {
      expect(typeof viaPackage[fn], fn).toBe("function");
    }
    for (const cls of ["Fake", "Clock", "IdGenerator", "Store", "Journal", "Router", "FakeHttpError", "FakeUnimplementedError"] as const) {
      expect(typeof viaPackage[cls], cls).toBe("function");
    }
  });

  it("exposes the shared primitives both provider tracks build on", () => {
    for (const fn of ["accountRef", "createChangeLog", "encodeToken", "decodeToken", "quirks", "webhooks", "mailboxes"] as const) {
      expect(typeof viaPackage[fn], fn).toBe("function");
    }
    for (const cls of ["SyncTokenError", "PageTokenError", "QuirkConfigError", "SnapshotError"] as const) {
      expect(typeof viaPackage[cls], cls).toBe("function");
    }
    expect(viaPackage.SNAPSHOT_VERSION).toBe(1);
  });
});
