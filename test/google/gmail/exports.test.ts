import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";

describe("gmail exports", () => {
  it("exposes the module, its hosts and the label helper from the package entry point", () => {
    expect(pkg.gmail.name).toBe("google.gmail");
    expect(pkg.GMAIL_HOSTS).toEqual(["gmail.googleapis.com", "www.googleapis.com"]);
    expect(typeof pkg.gmailLabelIds).toBe("function");
  });
});
