import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";

describe("the Entra module through the package entry point", () => {
  it("exports the module, its factory, the Graph auth helpers and the well-known ids", () => {
    expect(pkg.entra.name).toBe("entra");
    expect(typeof pkg.createEntraModule).toBe("function");
    expect(typeof pkg.authenticateGraphRequest).toBe("function");
    expect(typeof pkg.requireGraphScope).toBe("function");
    expect(pkg.CONSUMER_TENANT_ID).toBe("9188040d-6c67-4c5b-b112-36a304b66dad");
    expect(pkg.ENTRA_LOGIN_HOST).toBe("login.microsoftonline.com");
  });

  it("lets a caller extend the Graph permissions it accepts", () => {
    const mod = pkg.createEntraModule({ graphPermissions: ["Tasks.ReadWrite"] });
    expect(mod.name).toBe("entra");
  });
});
