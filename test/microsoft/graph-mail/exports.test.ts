import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";

describe("package exports", () => {
  it("exposes the Graph mail module", () => {
    expect((pkg as Record<string, unknown>).graphMail).toMatchObject({ name: "graph-mail" });
    expect((pkg as Record<string, any>).GRAPH_MESSAGE_PROPERTIES).toContain("internetMessageId");
  });
});
