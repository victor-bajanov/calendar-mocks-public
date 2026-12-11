/**
 * A Graph user whose UPN differs from its primary SMTP address (`attributes.mail`):
 * mail and meetings carry the SMTP address, the directory and sign-in the UPN,
 * as Exchange Online and Graph do.
 */
import { describe, expect, it } from "vitest";
import { entra } from "../../src/microsoft/entra/index.ts";
import { graphCalendar } from "../../src/microsoft/graph-calendar/index.ts";
import { graphDirectory } from "../../src/microsoft/directory/index.ts";
import { graphMail } from "../../src/microsoft/graph-mail/index.ts";
import { BASE_SEED, makeFake, signIn } from "./entra/helpers.ts";
import { graph, message, send } from "./graph-mail/helpers.ts";

const UPN = "b.upn@contoso.test";
/** Mixed case, as a directory's `mail` often is: Graph keeps it; matching ignores it. */
const SMTP = "Bob.Smith@contoso.test";
const ALICE = "alice@contoso.test";

async function world() {
  const seed = {
    ...BASE_SEED,
    accounts: [
      ...BASE_SEED.accounts,
      // The SMTP address is a proxy address too (aliases), so mail to it is delivered.
      { provider: "microsoft", address: UPN, tenant: BASE_SEED.tenants[0]!.id, displayName: "Bob Smith", aliases: [SMTP.toLowerCase()], attributes: { mail: SMTP } },
    ],
    graphMail: { permissions: [{ mailbox: UPN, delegate: ALICE, sendAs: true }] },
  };
  return makeFake(seed, { modules: [entra, graphCalendar, graphDirectory, graphMail], seedName: "upn-smtp" });
}

const SCOPE = ["openid", "profile", "email", "offline_access", "Mail.Send", "Mail.Read", "Mail.Send.Shared", "Calendars.ReadWrite", "User.Read", "User.ReadBasic.All"]
  .map((s) => (s.includes(".") ? `https://graph.microsoft.com/${s}` : s))
  .join(" ");

describe("UPN and primary SMTP differ", () => {
  it("signs in and lists the user by UPN, with the SMTP as mail and the email claim", async () => {
    const fake = await world();
    const t = await signIn(fake, UPN, { scope: SCOPE });
    const claims = JSON.parse(Buffer.from(t.id_token!.split(".")[1]!, "base64url").toString());
    expect(claims).toMatchObject({ preferred_username: UPN, email: SMTP });
    const me = await graph(fake, "GET", `/users/${UPN}`, { token: t.access_token });
    expect(me.body).toMatchObject({ userPrincipalName: UPN, mail: SMTP });
  });

  it("sends mail from the SMTP address, also when a delegate sends as the user", async () => {
    const fake = await world();
    const b = (await signIn(fake, UPN, { scope: SCOPE })).access_token;
    const a = (await signIn(fake, ALICE, { scope: SCOPE })).access_token;
    expect((await send(fake, b, message(ALICE, { subject: "Own" }))).status).toBe(202);
    expect((await send(fake, a, message(ALICE, { subject: "As", from: { emailAddress: { address: SMTP } } }))).status).toBe(202);
    // The shared mailboxes store every address lowercased (both providers).
    const smtp = SMTP.toLowerCase();
    const inbox = await graph(fake, "GET", "/me/mailFolders/inbox/messages", { token: a });
    const bySubject = Object.fromEntries(inbox.body.value.map((m: any) => [m.subject, m]));
    expect(bySubject.Own.from.emailAddress.address).toBe(smtp);
    expect(bySubject.Own.sender.emailAddress.address).toBe(smtp);
    expect(bySubject.As.from.emailAddress.address).toBe(smtp);
    const sent = await graph(fake, "GET", "/me/mailFolders/sentitems/messages", { token: b });
    expect(sent.body.value[0].from.emailAddress.address).toBe(smtp);
  });

  it("names the SMTP address as the organiser of the user's events", async () => {
    const fake = await world();
    const b = (await signIn(fake, UPN, { scope: SCOPE })).access_token;
    const created = await graph(fake, "POST", "/me/events", {
      token: b,
      body: { subject: "Sync", start: { dateTime: "2026-01-07T09:00:00", timeZone: "UTC" }, end: { dateTime: "2026-01-07T10:00:00", timeZone: "UTC" } },
      headers: { prefer: 'IdType="ImmutableId", outlook.timezone="UTC"' },
    });
    expect(created.status).toBe(201);
    expect(created.body.organizer.emailAddress).toEqual({ name: "Bob Smith", address: SMTP });
    expect(created.body.isOrganizer).toBe(true);
    expect(created.body.responseStatus.response).toBe("organizer");
  });
});
