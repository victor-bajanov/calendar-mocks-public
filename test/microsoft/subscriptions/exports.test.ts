import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";

describe("package exports", () => {
  it("exposes the Graph subscriptions module and its limits", () => {
    const p = pkg as Record<string, any>;
    expect(p.graphSubscriptions).toMatchObject({ name: "graph-subscriptions" });
    expect(p.GRAPH_SUBSCRIPTION_MAX_MINUTES).toBe(4230);
    expect(p.GRAPH_VALIDATION_TIMEOUT_MS).toBe(10_000);
  });
});
