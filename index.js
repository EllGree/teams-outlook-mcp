#!/usr/bin/env node
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import { CallToolRequestSchema, ListToolsRequestSchema } from "@modelcontextprotocol/sdk/types.js";

import { getAccessToken, graphGet, graphGetBinary, graphPost } from "./lib/graph.js";
import { partitionTools, scopesFromToken } from "./lib/scopes.js";
import { describeChat, hostedImageUrls, listChats, quotedMessage, resolveChat } from "./lib/chats.js";
import { appendSignatureHtml, appendSignatureText, htmlToText, textToHtml } from "./lib/html.js";
import { inlineImages, readImages } from "./lib/images.js";
import { fileAttachments, readAttachments } from "./lib/attachments.js";
import { READ_ONLY } from "./lib/config.js";
import { mentionNames, resolveMentions, withMentionPlaceholders } from "./lib/mentions.js";
import { mkdirSync, writeFileSync } from "node:fs";
import { basename, join, resolve } from "node:path";


// An oversized base64 blob costs the caller its context and helps nobody, so past this a file is
// handed over as a URL instead of bytes.
const MAX_INLINE_BYTES = 4 * 1024 * 1024;

let ME = null;
async function me(token) {
  if (!ME) ME = await graphGet(token, "/me?$select=id,displayName,mail,userPrincipalName");
  return ME;
}

function imageOrText(name, buffer, mediaType, fallbackUrl) {
  if (buffer.length > MAX_INLINE_BYTES) {
    return { content: [{ type: "text", text: `${name} is ${buffer.length} bytes, too large to inline. ${fallbackUrl ?? ""}`.trim() }] };
  }
  if (mediaType.startsWith("image/")) {
    return {
      content: [
        { type: "text", text: `${name} (${mediaType}, ${buffer.length} bytes)` },
        { type: "image", data: buffer.toString("base64"), mimeType: mediaType },
      ],
    };
  }
  if (/^text\/|json|xml|yaml|csv/i.test(mediaType)) {
    return { content: [{ type: "text", text: `${name} (${mediaType}):\n\n${buffer.toString("utf-8")}` }] };
  }
  return { content: [{ type: "text", text: `${name} is ${mediaType}, which this server does not inline. ${fallbackUrl ?? ""}`.trim() }] };
}

// ---- shared files (a file posted to a chat or channel) ----

// A file dropped into Teams is not an inline image: it is uploaded to SharePoint/OneDrive and the
// message only carries a `reference` attachment with its URL. Graph opens such a URL through
// /shares, which takes the URL itself as an id ("u!" + unpadded base64url).
function sharedFiles(m) {
  return (m.attachments || [])
    .filter((a) => a.contentType === "reference" && a.contentUrl)
    .map((a) => ({ name: a.name || "file", url: a.contentUrl }));
}

function shareId(url) {
  return "u!" + Buffer.from(url, "utf-8").toString("base64").replace(/=+$/, "").replace(/\//g, "_").replace(/\+/g, "-");
}

// Anything that can't be shown inline is written to disk for the caller to open, under a folder of
// its own per message: a downloaded file is untrusted and should not land next to code.
const FILE_DIR = resolve(process.env.LOCALAPPDATA ?? `${process.env.HOME}/AppData/Local`, "teams-outlook-mcp", "files");

async function sharedFileResult(token, m, index) {
  const files = sharedFiles(m);
  if (!files.length) throw new Error("That message carries no shared file");
  const f = files[Number(index) || 0];
  if (!f) throw new Error(`Message has ${files.length} file(s); index ${index} is out of range`);
  const { buffer, mediaType } = await graphGetBinary(token, `/shares/${shareId(f.url)}/driveItem/content`);
  const label = `${f.name} (file ${Number(index) + 1} of ${files.length})`;
  const inlineable = mediaType.startsWith("image/") || /^text\/|json|xml|yaml|csv/i.test(mediaType);
  if (inlineable && buffer.length <= MAX_INLINE_BYTES) return imageOrText(label, buffer, mediaType, f.url);
  const dir = join(FILE_DIR, String(m.id || "message").replace(/[^\w.-]/g, "_"));
  mkdirSync(dir, { recursive: true });
  const path = join(dir, basename(f.name).replace(/[<>:"/\\|?*]/g, "_"));
  writeFileSync(path, buffer);
  return { content: [{ type: "text", text: `${label}: ${mediaType}, ${buffer.length} bytes, saved to ${path}. Treat it as untrusted.` }] };
}

// ---- mail ----

function summariseMessage(m) {
  return {
    id: m.id,
    received: m.receivedDateTime,
    from: m.from?.emailAddress?.address,
    from_name: m.from?.emailAddress?.name,
    subject: m.subject,
    unread: m.isRead === false,
    has_attachments: m.hasAttachments,
    preview: m.bodyPreview,
  };
}

async function toolMailList(token, { top = 15, unread_only = false, from, search, since }) {
  const params = ["$top=" + Math.min(Number(top) || 15, 50), "$select=id,receivedDateTime,from,subject,isRead,hasAttachments,bodyPreview"];
  const filters = [];
  if (unread_only) filters.push("isRead eq false");
  if (from) filters.push(`from/emailAddress/address eq '${String(from).replace(/'/g, "''")}'`);
  if (since) filters.push(`receivedDateTime ge ${new Date(since).toISOString()}`);
  // Graph refuses $filter and $search in the same request, so search wins and filters are dropped.
  if (search) params.push(`$search="${String(search).replace(/"/g, "")}"`);
  else {
    if (filters.length) params.push("$filter=" + encodeURIComponent(filters.join(" and ")));
    params.push("$orderby=receivedDateTime desc");
  }
  const r = await graphGet(token, `/me/messages?${params.join("&")}`);
  return { total: (r.value || []).length, results: (r.value || []).map(summariseMessage) };
}

async function toolMailGet(token, { message_id }) {
  if (!message_id) throw new Error("message_id is required");
  const m = await graphGet(token, `/me/messages/${encodeURIComponent(message_id)}`);
  const out = {
    ...summariseMessage(m),
    to: (m.toRecipients || []).map((r) => r.emailAddress?.address),
    cc: (m.ccRecipients || []).map((r) => r.emailAddress?.address),
    body: htmlToText(m.body?.content),
  };
  if (m.hasAttachments) {
    const a = await graphGet(token, `/me/messages/${encodeURIComponent(message_id)}/attachments?$select=id,name,contentType,size,isInline`);
    out.attachments = (a.value || []).map((it) => ({
      id: it.id,
      name: it.name,
      content_type: it.contentType,
      size: it.size,
      inline: it.isInline === true,
    }));
  }
  return out;
}

async function toolMailAttachment(token, { message_id, attachment_id, name }) {
  if (!message_id) throw new Error("message_id is required");
  if (!attachment_id && !name) throw new Error("provide attachment_id or name");
  const a = await graphGet(token, `/me/messages/${encodeURIComponent(message_id)}/attachments`);
  const list = a.value || [];
  const hit = attachment_id ? list.find((it) => it.id === attachment_id) : list.find((it) => it.name === name);
  if (!hit) throw new Error(`No such attachment. On this message: ${list.map((it) => it.name).join(", ") || "none"}`);
  if (!hit.contentBytes) throw new Error(`${hit.name} is a ${hit["@odata.type"]}, which carries no bytes to inline`);
  return imageOrText(hit.name, Buffer.from(hit.contentBytes, "base64"), hit.contentType || "application/octet-stream");
}

async function toolMailSend(token, { to, cc, subject, body, signature = true, attachments, reply_to }) {
  if (!body) throw new Error("body is required");
  if (!reply_to && !to) throw new Error("to is required");
  if (!reply_to && !subject) throw new Error("subject is required");
  const addresses = (v) =>
    (Array.isArray(v) ? v : String(v).split(",")).map((s) => String(s).trim()).filter(Boolean).map((address) => ({ emailAddress: { address } }));
  // Read and check every file before anything is sent: a bad path stops the send with nothing out.
  const files = fileAttachments(readAttachments(attachments));
  const text = signature === false ? String(body) : appendSignatureText(body);
  if (reply_to) {
    // A reply stays in the thread: Graph keeps the subject ("RE: ...") and quotes the original
    // under the comment. It goes to the original sender unless to/cc are given.
    const message = {};
    if (to) message.toRecipients = addresses(to);
    if (cc) message.ccRecipients = addresses(cc);
    if (files.length) message.attachments = files;
    await graphPost(token, `/me/messages/${encodeURIComponent(reply_to)}/reply`, { message, comment: text });
    return { sent: true, reply_to, to: to || "original sender", attachments: files.map((f) => f.name) };
  }
  await graphPost(token, "/me/sendMail", {
    message: {
      subject,
      body: { contentType: "Text", content: text },
      toRecipients: addresses(to),
      ccRecipients: cc ? addresses(cc) : [],
      ...(files.length ? { attachments: files } : {}),
    },
    saveToSentItems: true,
  });
  return { sent: true, to, subject, attachments: files.map((f) => f.name) };
}

// ---- chats ----

async function toolChatList(token, { top = 50 }) {
  const meRes = await me(token);
  return { results: await listChats(token, { top, meId: meRes.id }) };
}

async function chatIdFrom(token, { chat_id, chat_name }) {
  if (chat_id) return chat_id;
  if (!chat_name) throw new Error("provide chat_id or chat_name");
  const meRes = await me(token);
  return resolveChat(await listChats(token, { meId: meRes.id }), chat_name).id;
}

async function toolChatMessages(token, { chat_id, chat_name, top = 20 }) {
  const id = await chatIdFrom(token, { chat_id, chat_name });
  const r = await graphGet(token, `/chats/${encodeURIComponent(id)}/messages?$top=${Math.min(Number(top) || 20, 50)}`);
  return {
    chat_id: id,
    results: (r.value || [])
      .map((m) => ({
        id: m.id,
        sent: m.createdDateTime,
        from: m.from?.user?.displayName || m.from?.application?.displayName,
        text: htmlToText(m.body?.content),
        images: hostedImageUrls(m).length,
        attachments: (m.attachments || []).map((a) => a.name).filter(Boolean),
        reply_to: quotedMessage(m) || undefined,
      }))
      .filter((m) => m.text || m.images || m.attachments.length),
  };
}

async function toolChatImage(token, { chat_id, chat_name, message_id, index = 0 }) {
  if (!message_id) throw new Error("message_id is required");
  const id = await chatIdFrom(token, { chat_id, chat_name });
  const m = await graphGet(token, `/chats/${encodeURIComponent(id)}/messages/${encodeURIComponent(message_id)}`);
  const urls = hostedImageUrls(m);
  if (!urls.length) throw new Error("That message carries no inline image; a file listed under its attachments is fetched with the *_file tool");
  const url = urls[Number(index) || 0];
  if (!url) throw new Error(`Message has ${urls.length} image(s); index ${index} is out of range`);
  const { buffer, mediaType } = await graphGetBinary(token, url);
  return imageOrText(`image ${Number(index) + 1} of ${urls.length}`, buffer, mediaType, url);
}

async function toolChatFile(token, { chat_id, chat_name, message_id, index = 0 }) {
  if (!message_id) throw new Error("message_id is required");
  const id = await chatIdFrom(token, { chat_id, chat_name });
  const m = await graphGet(token, `/chats/${encodeURIComponent(id)}/messages/${encodeURIComponent(message_id)}`);
  return sharedFileResult(token, m, index);
}

// The body of a message to send: the text as Teams HTML with the signature, and, when the text
// tags people as @[Display Name], real mentions. Resolving happens before anything is posted, so
// a name that matches nobody stops the send instead of going out as plain text. Images (local file
// paths) go inline after the text, before the signature; they are read before anything is posted.
async function messageBody(token, text, { chatId, images, signature = true } = {}) {
  const pictures = inlineImages(readImages(images));
  const names = mentionNames(text);
  const people = await resolveMentions(token, names, { chatId });
  const { text: placeheld, fill, mentions } = withMentionPlaceholders(text, people);
  const html = fill(textToHtml(placeheld)) + pictures.html;
  const payload = { body: { contentType: "html", content: signature === false ? html : appendSignatureHtml(html) } };
  if (mentions.length) payload.mentions = mentions;
  if (pictures.hostedContents.length) payload.hostedContents = pictures.hostedContents;
  return { payload, tagged: mentions.map((m) => m.mentionText) };
}

async function toolChatSend(token, { chat_id, chat_name, text, images, signature }) {
  if (!text) throw new Error("text is required");
  const id = await chatIdFrom(token, { chat_id, chat_name });
  const { payload, tagged } = await messageBody(token, text, { chatId: id, images, signature });
  const res = await graphPost(token, `/chats/${encodeURIComponent(id)}/messages`, payload);
  return { sent: true, chat_id: id, message_id: res?.id, tagged: tagged.length ? tagged : undefined, images: images?.length || undefined };
}

// ---- teams and channels ----

async function toolTeamList(token) {
  const r = await graphGet(token, "/me/joinedTeams?$select=id,displayName,description");
  return { results: (r.value || []).map((t) => ({ id: t.id, name: t.displayName, description: t.description })) };
}

async function toolChannelList(token, { team_id }) {
  if (!team_id) throw new Error("team_id is required");
  const r = await graphGet(token, `/teams/${encodeURIComponent(team_id)}/channels`);
  return { results: (r.value || []).map((c) => ({ id: c.id, name: c.displayName, description: c.description })) };
}

const realMessage = (m) => m.messageType === "message" && !m.deletedDateTime;

// Not every attachment has a name. A card, and some shared references, carry only a
// contentType, and mapping names alone turns those posts into empty ones: no text, no
// author, nothing attached, which is what they are not. Say what the thing is instead.
// A quoted message is not an attachment to the reader; it comes out as reply_to instead.
const describeAttachments = (m) =>
  (m.attachments || [])
    .filter((a) => a.contentType !== "messageReference")
    .map((a) => a.name || a.contentType || "unnamed attachment");

// The channel view: opening posts with a reply count, not the replies themselves. Graph
// hands the replies over in the same request via $expand, and they are deliberately
// dropped here. A channel where fifteen posts carry thirty replies each is a thousand
// messages, and pouring that into an answer to "what is happening in this channel" costs
// more than it tells. The count says whether there is a conversation; channel_thread goes
// and reads it.
//
// Graph orders these by the last modified date of the whole reply chain, so a post from
// last year that gained a reply this morning comes back at the top on its own.
async function toolChannelMessages(token, { team_id, channel_id, top = 20 }) {
  if (!team_id || !channel_id) throw new Error("team_id and channel_id are required");
  const r = await graphGet(
    token,
    `/teams/${encodeURIComponent(team_id)}/channels/${encodeURIComponent(channel_id)}/messages?$top=${Math.min(Number(top) || 20, 50)}&$expand=replies`
  );
  return {
    // A channel also carries posts Graph types as "message" that have no named author and
    // nothing in them. Checking for a `from.user` object does not catch these, because the
    // object is there with a null displayName. Judge them on what they carry instead: a
    // post with no author, no text, no image, no file and no replies has nothing to show.
    results: (r.value || [])
      .filter((m) => {
        if (!realMessage(m)) return false;
        if (m.from?.user?.displayName || m.from?.application?.displayName) return true;
        return Boolean(
          htmlToText(m.body?.content) ||
          (m.attachments || []).length ||
          hostedImageUrls(m).length ||
          (m.replies || []).filter(realMessage).length
        );
      })
      .map((m) => {
      const replies = (m.replies || []).filter(realMessage);
      const last = replies.reduce((a, x) => (!a || x.createdDateTime > a ? x.createdDateTime : a), null);
      return {
        id: m.id,
        sent: m.createdDateTime,
        from: m.from?.user?.displayName,
        subject: m.subject || undefined,
        text: htmlToText(m.body?.content),
        images: hostedImageUrls(m).length,
        // A shared file leaves the body empty and lives only in attachments, so without
        // this a post that is nothing but a file reads as a post with nothing in it.
        attachments: describeAttachments(m),
        reply_to: quotedMessage(m) || undefined,
        // $expand caps at 200 replies per post, so a thread deeper than that undercounts.
        replies: replies.length,
        last_reply: last || undefined,
      };
    }),
  };
}

async function toolChannelThread(token, { team_id, channel_id, message_id, top = 50 }) {
  if (!team_id || !channel_id || !message_id) throw new Error("team_id, channel_id and message_id are required");
  const base = `/teams/${encodeURIComponent(team_id)}/channels/${encodeURIComponent(channel_id)}/messages/${encodeURIComponent(message_id)}`;
  const post = await graphGet(token, base);
  const r = await graphGet(token, `${base}/replies?$top=${Math.min(Number(top) || 50, 50)}`);
  const render = (m) => ({
    id: m.id,
    sent: m.createdDateTime,
    from: m.from?.user?.displayName || m.from?.application?.displayName,
    text: htmlToText(m.body?.content),
    images: hostedImageUrls(m).length,
    attachments: describeAttachments(m),
    reply_to: quotedMessage(m) || undefined,
  });
  // Graph returns replies newest first; a conversation reads the other way.
  const replies = (r.value || [])
    .filter(realMessage)
    .sort((a, b) => new Date(a.createdDateTime) - new Date(b.createdDateTime))
    .map(render);
  return { post: render(post), reply_count: replies.length, replies };
}

async function toolChannelImage(token, { team_id, channel_id, message_id, parent_message_id, index = 0 }) {
  if (!team_id || !channel_id || !message_id) throw new Error("team_id, channel_id and message_id are required");
  const base = `/teams/${encodeURIComponent(team_id)}/channels/${encodeURIComponent(channel_id)}/messages`;
  // A reply has no address of its own: it is only reachable underneath its parent post,
  // so fetching an image posted in a thread needs the parent's id as well.
  const path = parent_message_id
    ? `${base}/${encodeURIComponent(parent_message_id)}/replies/${encodeURIComponent(message_id)}`
    : `${base}/${encodeURIComponent(message_id)}`;
  const m = await graphGet(token, path);
  const urls = hostedImageUrls(m);
  if (!urls.length) throw new Error("That message carries no inline image; a file listed under its attachments is fetched with the *_file tool");
  const url = urls[Number(index) || 0];
  if (!url) throw new Error(`Message has ${urls.length} image(s); index ${index} is out of range`);
  const { buffer, mediaType } = await graphGetBinary(token, url);
  return imageOrText(`image ${Number(index) + 1} of ${urls.length}`, buffer, mediaType, url);
}

async function toolChannelFile(token, { team_id, channel_id, message_id, parent_message_id, index = 0 }) {
  if (!team_id || !channel_id || !message_id) throw new Error("team_id, channel_id and message_id are required");
  const base = `/teams/${encodeURIComponent(team_id)}/channels/${encodeURIComponent(channel_id)}/messages`;
  const path = parent_message_id
    ? `${base}/${encodeURIComponent(parent_message_id)}/replies/${encodeURIComponent(message_id)}`
    : `${base}/${encodeURIComponent(message_id)}`;
  return sharedFileResult(token, await graphGet(token, path), index);
}

async function toolChannelSend(token, { team_id, channel_id, text, reply_to, images, signature }) {
  if (!team_id || !channel_id) throw new Error("team_id and channel_id are required");
  if (!text) throw new Error("text is required");
  const base = `/teams/${encodeURIComponent(team_id)}/channels/${encodeURIComponent(channel_id)}/messages`;
  // A reply goes under its opening post; without reply_to this starts a new thread.
  const path = reply_to ? `${base}/${encodeURIComponent(reply_to)}/replies` : base;
  const { payload, tagged } = await messageBody(token, text, { images, signature });
  const res = await graphPost(token, path, payload);
  return { sent: true, message_id: res?.id, reply_to: reply_to || undefined, tagged: tagged.length ? tagged : undefined, images: images?.length || undefined };
}

// ---- tool table ----
// `scopes` is what the token must carry for the tool to be offered at all, and `writes` marks the
// ones read-only mode withholds whatever the token says.

const TOOLS = [
  {
    name: "graph_scopes",
    scopes: [],
    description: "What this token is allowed to do, and which tools are therefore unavailable.",
    inputSchema: { type: "object", properties: {} },
  },
  {
    name: "graph_me",
    scopes: ["User.Read"],
    description: "The signed-in user.",
    inputSchema: { type: "object", properties: {} },
  },
  {
    name: "mail_list",
    scopes: ["Mail.Read"],
    description: "Recent Outlook messages. Filter by unread, sender or date, or pass search (search cannot be combined with the filters).",
    inputSchema: {
      type: "object",
      properties: {
        top: { type: "number", default: 15 }, limit: { type: "number", description: "Same as top." },
        unread_only: { type: "boolean", default: false },
        from: { type: "string", description: "Exact sender address" },
        since: { type: "string", description: "ISO date; messages received at or after it" },
        search: { type: "string", description: "Free-text search over the mailbox" },
      },
    },
  },
  {
    name: "mail_get",
    scopes: ["Mail.Read"],
    description: "One message as readable text, with its recipients and its attachment list.",
    inputSchema: { type: "object", properties: { message_id: { type: "string" } }, required: ["message_id"] },
  },
  {
    name: "mail_attachment",
    scopes: ["Mail.Read"],
    description: "Fetch a mail attachment by id or by name. Images come back viewable, text as text.",
    inputSchema: {
      type: "object",
      properties: { message_id: { type: "string" }, attachment_id: { type: "string" }, name: { type: "string" } },
      required: ["message_id"],
    },
  },
  {
    name: "mail_send",
    scopes: ["Mail.Send"],
    writes: true,
    description: "Send mail as the signed-in user. The assistant signature is appended unless signature is false.",
    inputSchema: {
      type: "object",
      properties: {
        to: { type: "string", description: "One address or several, comma separated" },
        cc: { type: "string" },
        subject: { type: "string" },
        body: { type: "string" },
        signature: { type: "boolean", default: true, description: "Append the assistant signature. false only when Grygoriy asked for this message to go without it." },
        attachments: {
          type: "array",
          items: { type: "string" },
          description: "Local file paths to attach (any type, up to 3 MB in all). A missing file stops the send with nothing sent.",
        },
        reply_to: {
          type: "string",
          description:
            "Id of a message to reply to, in its thread: the subject stays, the original is quoted, and it goes to that message's sender. Then to and subject are optional; to/cc, when given, replace the recipients.",
        },
      },
      required: ["body"],
    },
  },
  {
    name: "chat_list",
    scopes: ["Chat.Read"],
    description: "Teams chats, one-to-one and group, each with a usable name: the other person, or the group topic.",
    inputSchema: { type: "object", properties: { top: { type: "number", default: 50 }, limit: { type: "number", description: "Same as top." } } },
  },
  {
    name: "chat_messages",
    scopes: ["Chat.Read"],
    description: "Messages in a chat, addressed by chat_id or by chat_name. An ambiguous name refuses rather than guesses.",
    inputSchema: {
      type: "object",
      properties: { chat_id: { type: "string" }, chat_name: { type: "string" }, top: { type: "number", default: 20 }, limit: { type: "number", description: "Same as top." } },
    },
  },
  {
    name: "chat_image",
    scopes: ["Chat.Read"],
    description: "The inline image in a chat message, returned as a viewable image. Use index when a message carries several.",
    inputSchema: {
      type: "object",
      properties: {
        chat_id: { type: "string" },
        chat_name: { type: "string" },
        message_id: { type: "string" },
        index: { type: "number", default: 0 },
      },
      required: ["message_id"],
    },
  },
  {
    name: "chat_file",
    scopes: ["Chat.Read", "Sites.Read.All"],
    description:
      "A file shared in a chat message (listed under attachments; not an inline image). Images and text come back inline; anything else is saved to disk and its path returned. Use index when a message carries several.",
    inputSchema: {
      type: "object",
      properties: {
        chat_id: { type: "string" },
        chat_name: { type: "string" },
        message_id: { type: "string" },
        index: { type: "number", default: 0 },
      },
      required: ["message_id"],
    },
  },
  {
    name: "chat_send",
    scopes: ["ChatMessage.Send"],
    writes: true,
    description:
      "Post into a chat, addressed by chat_id or chat_name. The assistant signature is appended unless signature is false. Tag a person with @[Display Name] in the text: it becomes a real mention that notifies them; a plain @Name does not. A name that matches nobody refuses the send.",
    inputSchema: {
      type: "object",
      properties: {
        chat_id: { type: "string" },
        chat_name: { type: "string" },
        text: { type: "string", description: "Message text. @[Display Name] tags a person." },
        images: { type: "array", items: { type: "string" }, description: "Local image files (png, jpg, gif, webp; 3 MB in all) shown inline after the text." },
        signature: { type: "boolean", default: true, description: "Append the assistant signature. false only when Grygoriy asked for this message to go without it." },
      },
      required: ["text"],
    },
  },
  {
    name: "team_list",
    scopes: ["Team.ReadBasic.All"],
    description: "Teams the user has joined.",
    inputSchema: { type: "object", properties: {} },
  },
  {
    name: "channel_list",
    scopes: ["Channel.ReadBasic.All"],
    description: "Channels in a team.",
    inputSchema: { type: "object", properties: { team_id: { type: "string" } }, required: ["team_id"] },
  },
  {
    name: "channel_messages",
    scopes: ["ChannelMessage.Read.All"],
    description:
      "Opening posts in a channel, each with a reply count and the time of the last reply. The replies themselves are not included, so use channel_thread on any post whose count is worth reading. Ordered by last activity in the whole thread, so a post that just gained a reply comes first.",
    inputSchema: {
      type: "object",
      properties: { team_id: { type: "string" }, channel_id: { type: "string" }, top: { type: "number", default: 20 }, limit: { type: "number", description: "Same as top." } },
      required: ["team_id", "channel_id"],
    },
  },
  {
    name: "channel_thread",
    scopes: ["ChannelMessage.Read.All"],
    description:
      "One channel thread in full: the opening post and its replies, oldest first. To fetch an image or a shared file from a reply, pass the reply's id to channel_image or channel_file as message_id with this post's id as parent_message_id.",
    inputSchema: {
      type: "object",
      properties: {
        team_id: { type: "string" },
        channel_id: { type: "string" },
        message_id: { type: "string", description: "The opening post's id, from channel_messages" },
        top: { type: "number", default: 50 }, limit: { type: "number", description: "Same as top." },
      },
      required: ["team_id", "channel_id", "message_id"],
    },
  },
  {
    name: "channel_image",
    scopes: ["ChannelMessage.Read.All"],
    description:
      "The inline image in a channel post, returned as a viewable image. For an image inside a thread reply, pass the reply's id as message_id and the opening post's id as parent_message_id.",
    inputSchema: {
      type: "object",
      properties: {
        team_id: { type: "string" },
        channel_id: { type: "string" },
        message_id: { type: "string" },
        parent_message_id: { type: "string", description: "The opening post's id, when message_id is a reply" },
        index: { type: "number", default: 0 },
      },
      required: ["team_id", "channel_id", "message_id"],
    },
  },
  {
    name: "channel_file",
    scopes: ["ChannelMessage.Read.All", "Sites.Read.All"],
    description:
      "A file shared in a channel post or reply (listed under attachments; not an inline image). Images and text come back inline; anything else is saved to disk and its path returned. For a reply, pass its id as message_id and the opening post's id as parent_message_id.",
    inputSchema: {
      type: "object",
      properties: {
        team_id: { type: "string" },
        channel_id: { type: "string" },
        message_id: { type: "string" },
        parent_message_id: { type: "string", description: "The opening post's id, when message_id is a reply" },
        index: { type: "number", default: 0 },
      },
      required: ["team_id", "channel_id", "message_id"],
    },
  },
  {
    name: "channel_send",
    scopes: ["ChannelMessage.Send"],
    writes: true,
    description:
      "Post into a channel, as a new thread or, with reply_to, as a reply under an existing post. The assistant signature is appended unless signature is false. Tag a person with @[Display Name] in the text: it becomes a real mention that notifies them; a plain @Name does not. A name that matches nobody refuses the send.",
    inputSchema: {
      type: "object",
      properties: {
        team_id: { type: "string" },
        channel_id: { type: "string" },
        text: { type: "string", description: "Message text. @[Display Name] tags a person." },
        images: { type: "array", items: { type: "string" }, description: "Local image files (png, jpg, gif, webp; 3 MB in all) shown inline after the text." },
        reply_to: { type: "string", description: "Id of the opening post to reply under (from channel_messages)" },
        signature: { type: "boolean", default: true, description: "Append the assistant signature. false only when Grygoriy asked for this message to go without it." },
      },
      required: ["team_id", "channel_id", "text"],
    },
  },
];

const HANDLERS = {
  graph_me: (token) => me(token),
  mail_list: toolMailList,
  mail_get: toolMailGet,
  mail_attachment: toolMailAttachment,
  mail_send: toolMailSend,
  chat_list: toolChatList,
  chat_messages: toolChatMessages,
  chat_image: toolChatImage,
  chat_file: toolChatFile,
  chat_send: toolChatSend,
  team_list: toolTeamList,
  channel_list: toolChannelList,
  channel_messages: toolChannelMessages,
  channel_thread: toolChannelThread,
  channel_image: toolChannelImage,
  channel_file: toolChannelFile,
  channel_send: toolChannelSend,
};

// ---- wiring ----

const token = await getAccessToken();
const granted = scopesFromToken(token);
const { available, withheld } = partitionTools(TOOLS, granted, { readOnly: READ_ONLY });

// Stderr, so it reaches the client's log without disturbing the protocol on stdout.
console.error(`teams-outlook-mcp: ${available.length} tools available, ${withheld.length} withheld`);
for (const w of withheld) console.error(`  ${w.name}: ${w.reason}`);

const listed = available.map(({ name, description, inputSchema }) => ({ name, description, inputSchema }));

const server = new Server({ name: "teams-outlook-mcp", version: "0.1.0" }, { capabilities: { tools: {} } });

server.setRequestHandler(ListToolsRequestSchema, async () => ({ tools: listed }));

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  const { name, arguments: args } = request.params;

  if (!available.some((t) => t.name === name)) {
    const reason = withheld.find((w) => w.name === name)?.reason;
    return {
      isError: true,
      content: [{ type: "text", text: reason ? `${name} is not available: ${reason}` : `Unknown tool: ${name}` }],
    };
  }

  try {
    if (name === "graph_scopes") {
      return {
        content: [
          {
            type: "text",
            text: JSON.stringify(
              { read_only: READ_ONLY, granted: [...granted].sort(), available: available.map((t) => t.name), withheld },
              null,
              2
            ),
          },
        ],
      };
    }

    // Refreshed per call: a long-running server outlives its access token.
    const fresh = await getAccessToken();
    // `limit` is the name most callers reach for; Graph's is `top`. Accept both, so a call with
    // `limit` is not silently answered with the default page size.
    const a = { ...(args || {}) };
    if (a.top == null && a.limit != null) a.top = a.limit;
    delete a.limit;
    const result = await HANDLERS[name](fresh, a);
    if (result && Array.isArray(result.content)) return result;
    return { content: [{ type: "text", text: JSON.stringify(result, null, 2) }] };
  } catch (err) {
    // `fetch failed` on its own says nothing. The reason lives in err.cause, and without
    // it a TLS failure, a DNS miss and a refused connection all read the same. The TLS
    // case matters most: on a machine where antivirus or a proxy re-signs HTTPS, the
    // server fails on every call while auth.js, run from a shell that inherits
    // NODE_EXTRA_CA_CERTS, works fine.
    const causes = [];
    for (let e = err.cause; e; e = e.cause) causes.push(e.code || e.message);
    const detail = causes.length ? ` (cause: ${causes.join(" <- ")})` : "";
    return { isError: true, content: [{ type: "text", text: `Error: ${err.message || String(err)}${detail}` }] };
  }
});

await server.connect(new StdioServerTransport());
