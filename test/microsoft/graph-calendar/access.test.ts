import { describe, expect, it } from "vitest";
import { defineModule } from "../../../src/index.ts";
import { entra } from "../../../src/microsoft/entra/index.ts";
import { graphCalendar, graphCalendars } from "../../../src/microsoft/graph-calendar/index.ts";
import { createEvent, eventBody, graph, graphErrorCode, makeFake, SCOPE_RO, SCOPE_SHARED, SEED, tokenFor } from "./helpers.ts";

const START = "2026-01-07T09:00:00";
const END = "2026-01-07T10:00:00";
const WINDOW = "startDateTime=2026-01-05T00:00:00Z&endDateTime=2026-01-12T00:00:00Z";

describe("/users/{id | userPrincipalName}", () => {
  it("addresses the caller's own mailbox by UPN, alias or object id, like /me", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test");
    const alice = fake.store.directory.findAccount("microsoft", "alice@contoso.test")!;
    const ev = await createEvent(fake, token, eventBody("Own", START, END), "/users/ALICE@contoso.test");
    for (const who of ["alice@contoso.test", "al@contoso.test", alice.subject]) {
      const res = await graph(fake, "GET", `/users/${encodeURIComponent(who)}/events/${encodeURIComponent(ev.id)}`, { token });
      expect(res.status, who).toBe(200);
    }
    const me = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token });
    expect(me.body.value.map((e: any) => e.id)).toEqual([ev.id]);
  });

  it("refuses another mailbox in the tenant with 403 ErrorAccessDenied when nothing grants access", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test", SCOPE_SHARED);
    const res = await graph(fake, "GET", `/users/dave@contoso.test/calendarView?${WINDOW}`, { token });
    expect(res.status).toBe(403);
    expect(graphErrorCode(res)).toBe("ErrorAccessDenied");
  });

  it("answers an unknown user, a user of another tenant, or a non-Microsoft address as 404 ErrorInvalidUser", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test", SCOPE_SHARED);
    for (const who of ["nobody@contoso.test", "bob@fabrikam.test", "gina@example.com"]) {
      const res = await graph(fake, "GET", `/users/${who}/calendarView?${WINDOW}`, { token });
      expect(res.status, who).toBe(404);
      expect(graphErrorCode(res)).toBe("ErrorInvalidUser");
    }
  });

  it("lets an access rule (sharing, a later module) grant another mailbox, reads and writes separately", async () => {
    const sharing = defineModule({
      name: "test-sharing",
      setup(ctx) {
        graphCalendars(ctx).addAccessRule(({ principal, owner, need }) =>
          principal.address === "alice@contoso.test" && owner.address === "dave@contoso.test" && need === "read",
        );
      },
    });
    const fake = await makeFake(SEED, [entra, graphCalendar, sharing]);
    const dave = await tokenFor(fake, "dave@contoso.test");
    const ev = await createEvent(fake, dave, eventBody("Dave's", START, END));
    const alice = await tokenFor(fake, "alice@contoso.test", SCOPE_SHARED);
    const read = await graph(fake, "GET", `/users/dave@contoso.test/calendarView?${WINDOW}`, { token: alice });
    expect(read.status).toBe(200);
    expect(read.body.value.map((e: any) => e.id)).toEqual([ev.id]);
    const write = await graph(fake, "PATCH", `/users/dave@contoso.test/events/${encodeURIComponent(ev.id)}`, { token: alice, body: { subject: "x" } });
    expect(write.status).toBe(403);
    // The rule doesn't make /me read the owner's mailbox.
    const own = await graph(fake, "GET", `/me/events/${encodeURIComponent(ev.id)}`, { token: alice });
    expect(own.status).toBe(404);
  });

  it("needs a .Shared scope for another mailbox even when access is granted", async () => {
    const sharing = defineModule({
      name: "test-sharing",
      setup(ctx) {
        graphCalendars(ctx).addAccessRule(() => true);
      },
    });
    const fake = await makeFake(SEED, [entra, graphCalendar, sharing]);
    const alice = await tokenFor(fake, "alice@contoso.test");
    const res = await graph(fake, "GET", `/users/dave@contoso.test/calendarView?${WINDOW}`, { token: alice });
    expect(res.status).toBe(403);
    expect(graphErrorCode(res)).toBe("ErrorAccessDenied");
  });
});

describe("scopes", () => {
  it("lets Calendars.Read read but not write", async () => {
    const fake = await makeFake();
    // Consent is cumulative per account, so this account never consents to more.
    const ro = await tokenFor(fake, "dave@contoso.test", SCOPE_RO);
    const missing = "AAkAL" + "x".repeat(40) + "=";
    expect((await graph(fake, "GET", `/me/events/${missing}`, { token: ro })).status).toBe(404);
    expect((await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token: ro })).status).toBe(200);
    for (const [method, path, body] of [
      ["POST", "/me/events", eventBody("X", START, END)],
      ["PATCH", `/me/events/${missing}`, { subject: "x" }],
      ["DELETE", `/me/events/${missing}`, undefined],
    ] as const) {
      const res = await graph(fake, method, path, { token: ro, ...(body ? { body } : {}) });
      expect(res.status, method).toBe(403);
      expect(graphErrorCode(res)).toBe("ErrorAccessDenied");
    }
  });

  it("refuses a token with no calendar scope at all", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "alice@contoso.test", "openid https://graph.microsoft.com/Mail.Send");
    const res = await graph(fake, "GET", `/me/calendarView?${WINDOW}`, { token });
    expect(res.status).toBe(403);
  });

  it("serves a personal account's own calendar", async () => {
    const fake = await makeFake();
    const token = await tokenFor(fake, "carol@outlook.test");
    const ev = await createEvent(fake, token, eventBody("Mine", START, END));
    expect(ev.organizer.emailAddress.address).toBe("carol@outlook.test");
  });
});
