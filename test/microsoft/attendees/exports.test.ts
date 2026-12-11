import { describe, expect, it } from "vitest";
import * as pkg from "calendar-mocks";

describe("package exports", () => {
  it("exposes the Graph attendees module, its factory and the private-item placeholder", () => {
    const p = pkg as Record<string, any>;
    expect(p.graphAttendees).toMatchObject({ name: "graph-attendees" });
    expect(p.createGraphAttendeesModule({ mail: false })).toMatchObject({ name: "graph-attendees" });
    expect(Object.keys(p.GRAPH_RESPONSE_ACTIONS)).toEqual(["accept", "tentativelyAccept", "decline"]);
    expect(p.GRAPH_PRIVATE_SUBJECT).toBe("Private");
  });
});
