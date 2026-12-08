# teams-outlook-mcp

MCP server for Microsoft Teams and Outlook over the Graph API.

**The token decides what the server offers.** The tool list is derived at startup from the `scp` claim of the access token: a permission that was never consented to produces no tool, and one granted later produces one on the next restart, with no code change. `graph_scopes` reports what was granted and why anything is missing.

## Tools

| Tool | Needs |
|---|---|
| `graph_scopes` | nothing |
| `graph_me` | `User.Read` |
| `mail_list`, `mail_get`, `mail_attachment` | `Mail.Read` |
| `mail_send` | `Mail.Send` |
| `chat_list`, `chat_messages`, `chat_image` | `Chat.Read` |
| `chat_file` | `Chat.Read`, `Sites.Read.All` |
| `chat_send` | `ChatMessage.Send` |
| `team_list` | `Team.ReadBasic.All` |
| `channel_list` | `Channel.ReadBasic.All` |
| `channel_messages`, `channel_thread`, `channel_image` | `ChannelMessage.Read.All` |
| `channel_file` | `ChannelMessage.Read.All`, `Sites.Read.All` |
| `channel_send` | `ChannelMessage.Send` |

Images come back as images rather than links, from mail attachments and from the inline images in Teams messages alike, so a screenshot someone posted can actually be read.

A file dropped into a chat or channel is not an inline image: Teams uploads it to SharePoint and the message only lists it under attachments. `chat_file` and `channel_file` fetch it through Graph `/shares` (needs `Sites.Read.All`). Images and text come back inline; anything else is saved under `%LOCALAPPDATA%\teams-outlook-mcp\files\<message id>\` and the path is returned.

Chats are addressed by `chat_id` or by `chat_name`: a group chat by its topic, a one-to-one by the other person. A name matching several chats refuses rather than guesses, because a send cannot be taken back.

Every outbound message carries the assistant signature by default. `mail_send`, `chat_send` and `channel_send` take `signature: false` to leave it out of one message: for a message the user wants to go out as their own.

To tag someone in `chat_send` or `channel_send`, write `@[Display Name]` in the text, e.g. `cc @[Martin Nedbal]`. It becomes a real Teams mention that notifies the person; a plain `@Name` is only text. The person is looked up among the members of the chat being written to, then of all your chats, then your relevant people (`/me/people`), so no extra permission is needed. Case and accents don't matter. A name that matches nobody, or two different people, stops the send with nothing posted. `channel_send` also takes `reply_to` (the id of an opening post) to answer in a thread instead of starting a new one.

Both send tools take `images`: a list of local image files (png, jpg, gif or webp, up to 3 MB in all). They are shown inline after the text, as Teams shows a pasted screenshot, not as attachments. A missing file or another format stops the send with nothing posted.

`mail_send` takes `attachments`: a list of local file paths of any type, attached as ordinary mail attachments, up to 3 MB in all (Graph refuses a sendMail request much above 4 MB, and base64 grows the bytes by a third; bigger files would need an upload session). A missing file stops the send with nothing sent.

`mail_send` also takes `reply_to`, the id of a message (from `mail_list`), to answer in that message's thread through Graph `/reply`: the subject stays, the original is quoted under the text, and the reply goes to the original sender. `to` and `subject` are then optional; `to` / `cc`, when given, replace the recipients.

## Install

Needs Node 18 or newer.

```
npm install
node auth.js
```

`auth.js` is a device-code sign-in: it prints a URL and a code, waits, then caches the tokens and prints the scopes that were actually granted.

A scope needing an administrator's approval blocks the whole consent screen, not only itself, so a run can leave one out and come back for it once an admin has granted it:

```
node auth.js --without Channel.ReadBasic.All
```

Register the server with your MCP client as stdio: command `node`, argument the full path to `index.js`.

## Config

`config.json` next to `index.js`, or the matching environment variables. A value left at the example placeholder counts as absent, so a half-filled `config.json` falls through to the environment instead of sending a placeholder to Entra.

| Key | Environment | Meaning |
|---|---|---|
| `tenantId` | `TEAMS_OUTLOOK_MCP_TENANT_ID` | Your Entra tenant. Required. |
| `clientId` | `TEAMS_OUTLOOK_MCP_CLIENT_ID` | The app registration to sign in against. Required. |
| `signature` | `TEAMS_OUTLOOK_MCP_SIGNATURE` | Appended to every message sent. Defaults to a generic one rather than to nothing, so a reader can always tell a program wrote it. |
| `tokenPath` | `TEAMS_OUTLOOK_MCP_TOKENS` | Where the token cache lives. Defaults to `%LOCALAPPDATA%\teams-outlook-mcp\tokens.json`. |
| `readOnly` | `TEAMS_OUTLOOK_MCP_READONLY` | Withholds every sending tool whatever the token allows. |

`config.json` is gitignored. The token cache is deliberately this server's own: another tool refreshing the same cache with a narrower scope list would quietly cost this one its permissions.

## Notes

- A scope consented after the cache was written never arrives through a refresh. Azure answers `AADSTS65001`, and signing in again is the way through; the error says so.
- Inline images in Teams are not attachments. They live in the message body as absolute Graph `hostedContents` URLs and `message.attachments` stays empty. Mail is the other shape: inline images are attachments with `isInline` and a `contentId` that the body references as `cid:`.
- Graph refuses `$filter` and `$search` in one request, so `mail_list` drops the filters when a search is given.
- Attachments over 4 MB are described rather than inlined.

## Tests

```
npm test
```

Covers the scope gating and the chat name resolution, which are the parts where being wrong is either invisible or expensive.
