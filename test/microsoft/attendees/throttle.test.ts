import { describe, expect, it } from "vitest";
import { control, copy, createEvent, DAVE, ALICE, fullToken, graphErrorCode, makeFake, meeting, respond } from "./helpers.ts";

describe("throttle (graph-attendees)", () => {
  it("answers an RSVP with 429 TooManyRequests and Retry-After instead of recording it", async () => {
    const fake = await makeFake();
    const alice = await fullToken(fake, ALICE);
    const dave = await fullToken(fake, DAVE);
    const org = await createEvent(fake, alice, meeting("Sync", [DAVE]));
    const c = await copy(fake, dave, org.iCalUId);
    expect((await control(fake, "PUT", "/quirks", { quirks: [{ name: "throttle", times: 1, scope: { modules: ["graph-attendees"] } }] })).status).toBe(200);
    const res = await respond(fake, dave, c.id, "accept");
    expect(res.status).toBe(429);
    expect(res.headers.get("retry-after")).toBe("1");
    expect(graphErrorCode(res)).toBe("TooManyRequests");
    expect((await copy(fake, dave, org.iCalUId)).responseStatus.response).not.toBe("accepted");
    expect((await respond(fake, dave, c.id, "accept")).status).toBe(202);
  });
});
