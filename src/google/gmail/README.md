# Gmail API v1 (`google.gmail`)

Mount `gmail` after `googleOAuth` (it authenticates with `googleBearer`, and
its seed section looks up the OAuth module's accounts). Hosts:
`gmail.googleapis.com` and `www.googleapis.com`. Paths under
`/gmail/v1/users/{userId}`, where `userId` is `me` or the caller's own
address (anything else is Google's `403 Delegation denied for <caller>`).

Mail lives in the shared mailboxes (`src/shared/mailbox.ts`): a send
delivers to every recipient that is a fake account, on any provider, and
mail other modules deliver to a Google account shows up here.

| Endpoint | Modelled |
|---|---|
| `POST messages/send` | JSON `{raw, threadId?}` (base64url or base64 RFC 822, nested multipart, base64 and quoted-printable bodies, RFC 2047 headers, attachments). Adds `Date` and `Message-ID` when missing, drops `Bcc` from the stored source. Answers `{id, threadId, labelIds}`. Scopes: `gmail.send`, `gmail.compose`, `gmail.modify` |
| `GET messages` | `q`, `maxResults` (1–500, default 100), `pageToken`, `labelIds`, `includeSpamTrash`; newest first by internal date; `{messages:[{id,threadId}], nextPageToken?, resultSizeEstimate}`, or `{resultSizeEstimate:0}` |
| `GET messages/{id}` | `format=full` (default) / `metadata` (+ `metadataHeaders`) / `minimal` / `raw`; `payload` tree with `partId`s, decoded headers, `body.data` (base64url, padded) or `body.attachmentId` for a leaf with a filename |
| `GET messages/{id}/attachments/{attachmentId}` | `{size, data}` |
| `GET settings/sendAs`, `settings/sendAs/{email}` | the primary address (`isPrimary`) plus seeded aliases with `verificationStatus`. Scopes: `gmail.readonly`, `gmail.modify`, `gmail.settings.basic`, `gmail.metadata` |

Anything else (drafts, labels, threads, history, modify, `/upload/*`, a body
field or query parameter not listed) is `501 fake_unimplemented`.

## Behaviour

- **From**: kept when it is the account, one of its directory aliases, or a
  send-as alias with `verificationStatus: "accepted"`; any other From is
  rewritten to the account's address (display name kept). A missing From
  becomes the account's name and address.
- **Mail to yourself** is one message labelled `UNREAD`, `SENT`, `INBOX`.
- **Labels**: `UNREAD` (unread), `SENT`, `INBOX` from the mailbox folders,
  plus `STARRED`/`IMPORTANT` when seeded.
- **Search** (`q=`): bare words and "phrases", `from:` `to:` (any recipient)
  `cc:` `bcc:` `subject:` `in:sent|inbox|anywhere` `is:unread|read|starred`
  `label:` `has:attachment` `filename:` `rfc822msgid:` `after:`/`before:`
  (epoch seconds, or a `YYYY/MM/DD`, `YYYY-MM-DD` or `MM/DD/YYYY` date taken
  as midnight Pacific time, as Gmail documents; `after` inclusive, `before`
  exclusive) `newer_than:`/`older_than:` (`d`, `m`, `y`), each negatable with
  `-`; terms are ANDed. `OR`, grouping, `size`, `category`, `in:spam` and
  friends are 501. Matching is case-insensitive substring, not Gmail's word
  tokenisation. Under `gmail.metadata` alone, `q` is `403`, and `full`/`raw`
  formats are `403`.
- **Mail without a raw source** (seeded, or from another provider's module)
  is rendered to RFC 822 on read (text and HTML as a multipart/alternative,
  wrapped in multipart/mixed with attachments).
- **Errors** use the Google API envelope: `400 INVALID_ARGUMENT` (`'raw'
  RFC822 payload message string or uploading message via /upload/* URL
  required`, `Recipient address required`, `Invalid id value`, `Invalid
  attachment token`, `Invalid pageToken`), `403 PERMISSION_DENIED`, `404
  NOT_FOUND` (`Requested entity was not found.`), and the bearer helper's
  401/403.

Known gaps: the sender's stored source has no `Bcc` header (the structured
`bcc` is kept and searchable); attachment ids are stable (Gmail's change per
read); `historyId` is a per-fake counter, not a history log; `threadId` on
send must name a thread in the sender's mailbox but subjects aren't checked.

## Quirk

`send_as_unverified` (no params): the account's `accepted` send-as aliases
read as `verificationStatus: "pending"` in `settings/sendAs` list and get,
and a send with one as From has its From rewritten to the account's address,
as for a seeded `pending` alias. The stored aliases don't change, so turning
the quirk off restores them. It spends a use per sendAs read or send only
for an account that has an accepted alias. Scope it by the account
(`accounts`) or by route (`google.gmail/messages.send`,
`google.gmail/settings.sendAs.list`, `google.gmail/settings.sendAs.get`).

## Seed

```json
{"gmail": {
  "sendAs": [{"account": "a@example.test", "sendAsEmail": "boss@example.test",
              "displayName": "Boss", "verificationStatus": "accepted"}],
  "messages": [{"account": "a@example.test", "labelIds": ["INBOX", "UNREAD"],
                "from": {"name": "B", "address": "b@example.test"}, "to": ["a@example.test"],
                "subject": "Hi", "text": "…", "html": "…",
                "attachments": [{"filename": "invite.ics", "contentType": "text/calendar", "contentBase64": "…"}]}]
}}
```

`verificationStatus` is `accepted` (default) or `pending`; a `pending` alias
reproduces "no verified send-as alias" (the From is rewritten). Seeded
messages are stored at the current virtual time and deliver nothing.
