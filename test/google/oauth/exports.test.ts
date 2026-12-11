import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";

describe("google oauth exports", () => {
  it("exposes the module and the bearer helper from the package entry point", () => {
    expect(pkg.googleOAuth.name).toBe("google.oauth");
    expect(typeof pkg.googleBearer).toBe("function");
  });
});
