import { describe, expect, it } from "vitest";
import { ALICE, BOB, call, ok, rulePath, setup, share, token } from "./helpers.ts";

/**
 * The delegated-access round trip a client makes with only the delegate's
 * token: look the principal's calendar up in its own list, insert it when
 * missing, read `accessRole`, and take a refused calendar out again.
 */
const FIELDS = "id,accessRole,timeZone,primary";

async function verify(fake: Awaited<ReturnType<typeof setup>>, delegateToken: string, principal: string) {
  const entry = `/users/me/calendarList/${encodeURIComponent(principal)}`;
  let got = await call(fake, delegateToken, "GET", entry, { query: { fields: FIELDS } });
  let inserted = false;
  if (got.status === 404) {
    const ins = await call(fake, delegateToken, "POST", "/users/me/calendarList", { body: { id: principal } });
    if (ins.status === 404) return { kind: "not_found" as const };
    inserted = ins.status === 200;
    got = await call(fake, delegateToken, "GET", entry, { query: { fields: FIELDS } });
  }
  const body = await ok(got);
  if (!["writer", "owner", "writerWithoutPrivateAccess"].includes(body.accessRole)) {
    if (inserted) await ok(call(fake, delegateToken, "DELETE", entry), 204);
    return { kind: "not_writable" as const, accessRole: body.accessRole };
  }
  return { kind: "writable" as const, entry: body };
}

describe("delegated access, as a delegate's client sees it", () => {
  it("finds a writable share and the role that says whether private events are visible", async () => {
    const fake = await setup({ googleCalendar: { calendars: [{ account: ALICE, timeZone: "Australia/Sydney" }] } });
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    expect(await verify(fake, b, ALICE)).toEqual({ kind: "not_found" });
    await share(fake, a, BOB, "writer");
    expect(await verify(fake, b, ALICE)).toEqual({ kind: "writable", entry: { id: ALICE, accessRole: "writer", timeZone: "Australia/Sydney" } });
    await ok(call(fake, a, "PUT", rulePath("primary", `user:${BOB}`), { body: { role: "writerWithoutPrivateAccess", scope: { type: "user", value: BOB } } }));
    expect(await verify(fake, b, ALICE)).toMatchObject({ kind: "writable", entry: { accessRole: "writerWithoutPrivateAccess" } });
  });

  it("a read-only share is refused and leaves the delegate's list as it was", async () => {
    const fake = await setup();
    const a = await token(fake, ALICE);
    const b = await token(fake, BOB);
    await share(fake, a, BOB, "reader");
    expect(await verify(fake, b, ALICE)).toEqual({ kind: "not_writable", accessRole: "reader" });
    const list = await ok(call(fake, b, "GET", "/users/me/calendarList"));
    expect(list.items.map((e: { id: string }) => e.id)).toEqual([BOB]);
  });

  it("the delegate's own primary reads primary: true", async () => {
    const fake = await setup();
    const b = await token(fake, BOB);
    expect(await verify(fake, b, BOB)).toMatchObject({ kind: "writable", entry: { id: BOB, accessRole: "owner", primary: true } });
  });
});
