# Graph mail (`graph-mail`)

Microsoft Graph mail on `graph.microsoft.com/v1.0`, for `/me` and
`/users/{id | userPrincipalName}`. Mount it with Entra:
`createFake({ modules: [entra, graphMail] })`. Bearer tokens are checked
with `authenticateGraphRequest`; mail lives in the shared mailbox store
(`mailboxes(ctx)`), so a message sent here lands in the Inbox of any fake
recipient, Google or Microsoft.

## Routes

| Route | Notes |
|---|---|
| `POST …/sendMail` | JSON body `{message, saveToSentItems?}` only (the MIME format is a 501). `message`: `subject`, `body` (`contentType` HTML/Text), `toRecipients`, `ccRecipients`, `bccRecipients`, `replyTo`, `from`, `attachments` (`#microsoft.graph.fileAttachment` only: `name`, `contentType`, `contentBytes`, `isInline`, `contentId`). Any other field is a 501. 202, empty body. Needs `Mail.Send`. |
| `GET …/mailFolders/{inbox\|sentitems}/messages` | Well-known names, any case; another folder is a 501. |
| `GET …/messages` | Every folder. |
| `GET …/messages/{id}` | `$select`. |
| `GET …/messages/{id}/attachments[/{attachmentId}]` | `contentBytes` is standard base64. |

Reads need `Mail.Read` or `Mail.ReadWrite` on your own mailbox.

**Lists** take `$top` (1–1000, default 10), `$skip` (the `@odata.nextLink`
carries the query plus `$skip`, built with `ctx.link`), `$select` (an
unknown property is 400 `RequestBroker--ParseUri`), `$orderby`
(`sentDateTime`, `receivedDateTime`, `subject`; default
`receivedDateTime desc`), `$search` (a plain phrase over subject and body;
with `$filter` or `$orderby` it is a 400) and `$filter`, clauses joined by
`and`:

- `sentDateTime|receivedDateTime eq|ne|gt|ge|lt|le <ISO instant>` (a bad literal is 400 `BadRequest`)
- `subject|from/emailAddress/address|sender/emailAddress/address|internetMessageId|conversationId eq|ne '…'` (case-insensitive)
- `contains|startswith|endswith(<string property>, '…')`
- `toRecipients|ccRecipients|bccRecipients/any(r: r/emailAddress/address eq '…')`
- `hasAttachments|isRead|isDraft eq|ne true|false`

`or`, `not` and anything else is a 501. As live, `$orderby` properties must
lead the `$filter` in the same order, else 400 `InefficientFilter`.

**`Prefer`**: `IdType="ImmutableId"` (answered with `Preference-Applied`;
ids are immutable anyway) and `outlook.timezone` (no effect: message times
are UTC). Any other preference, `outlook.body-content-type` included, is a
501. `sendMail` takes no `Prefer`.

Rendered messages carry Graph's properties except `webLink`; times are UTC
whole seconds. Sent mail is `isRead: true`, delivered copies `false`.

## Addresses

A mailbox sends from its primary SMTP address, `attributes.mail` (default
the address, i.e. the UPN): its own mail's `from` and `sender`, and a
delegate's Send As, carry the SMTP address, as Exchange stamps them, never
a UPN that differs from it.

## Delegation

A grant per (mailbox, delegate), seeded:

- `/me/sendMail` with `from` = another mailbox: `sendAs` sends as it
  (`from` and `sender` the mailbox), `sendOnBehalf` on its behalf (`sender`
  the delegate); the copy is filed in the delegate's Sent Items. Without a
  grant: 403 `ErrorSendAsDenied`, nothing stored. `from` = your own address
  is an ordinary send.
- `/users/{other}/sendMail`: needs `sendAs` (else 404 `ErrorItemNotFound`,
  as seen live even with Send on Behalf) and `Mail.Send.Shared` (else 403
  `ErrorAccessDenied`); filed in that mailbox's Sent Items.
- Reading `/users/{other}/…` needs `fullAccess` and `Mail.Read.Shared` or
  `Mail.ReadWrite.Shared` (add them with
  `createEntraModule({ graphPermissions })`); else 403 `ErrorAccessDenied`.
- An unknown user is 404 `ErrorInvalidUser`.

## Seed

```json
{
  "graphMail": {
    "permissions": [{ "mailbox": "alice@contoso.test", "delegate": "dave@contoso.test",
                      "sendAs": true, "sendOnBehalf": false, "fullAccess": false }],
    "messages": [{ "mailbox": "alice@contoso.test", "folder": "inbox", "isRead": false,
                   "message": { "subject": "Hi", "from": { "emailAddress": { "address": "dave@contoso.test" } },
                                "toRecipients": [{ "emailAddress": { "address": "alice@contoso.test" } }],
                                "body": { "contentType": "Text", "content": "…" } } }]
  }
}
```

Seeded messages take the `sendMail` message format, are filed at the
current virtual time and are never delivered.
