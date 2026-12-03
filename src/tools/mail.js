// Mail tools. Read inbox/folders + create drafts. Deliberately no send/delete/move tool (the user presses Send in Outlook).
import { z } from "zod";
import { request } from "../graph.js";

const recipients = (addresses = []) => addresses.map((address) => ({ emailAddress: { address } }));

const json = (o) => ({ content: [{ type: "text", text: JSON.stringify(o, null, 2) }] });
const addr = (r) => (r?.emailAddress ? `${r.emailAddress.name ?? ""} <${r.emailAddress.address}>`.trim() : undefined);
const summary = (m) => ({
  id: m.id,
  subject: m.subject,
  from: addr(m.from),
  receivedDateTime: m.receivedDateTime,
  isRead: m.isRead,
  hasAttachments: m.hasAttachments,
  importance: m.importance,
  preview: m.bodyPreview,
  conversationId: m.conversationId,
  webLink: m.webLink,
});

export function register(server) {
  server.tool(
    "mail_list_messages",
    "List messages in a mail folder (default Inbox), newest first. Read-only. Use `search` for a keyword search (then results are relevance-ordered, not by date).",
    {
      folder: z.string().default("inbox").describe("Well-known name (inbox, sentitems, drafts, archive, deleteditems, junkemail) or a folder id"),
      top: z.number().int().min(1).max(50).default(20),
      unread_only: z.boolean().default(false),
      from: z.string().optional().describe("Only messages from this email address (ignored when `search` is set)"),
      since: z.string().optional().describe("ISO date/time; only messages received on or after it (ignored when `search` is set)"),
      search: z.string().optional().describe("Free-text search (subject, body, sender)"),
    },
    async ({ folder, top, unread_only, from, since, search }) => {
      const params = {
        $top: top,
        $select: "id,subject,from,receivedDateTime,isRead,hasAttachments,importance,bodyPreview,conversationId,webLink",
      };
      if (search) {
        params.$search = `"${search.replace(/"/g, "")}"`;
      } else {
        params.$orderby = "receivedDateTime desc";
        const filters = [];
        if (unread_only) filters.push("isRead eq false");
        if (from) filters.push(`from/emailAddress/address eq '${from.replace(/'/g, "''")}'`);
        if (since) filters.push(`receivedDateTime ge ${new Date(since).toISOString()}`);
        if (filters.length) params.$filter = filters.join(" and ");
      }
      const r = await request("GET", `me/mailFolders/${encodeURIComponent(folder)}/messages`, { params });
      return json(r.value.map(summary));
    },
  );

  server.tool(
    "mail_get_message",
    "Get one email by id, including its body as plain text and attachment names. Read-only; does not mark it as read.",
    {
      id: z.string().describe("Message id from mail_list_messages"),
      max_body_chars: z.number().int().min(100).max(200000).default(20000),
    },
    async ({ id, max_body_chars }) => {
      const m = await request("GET", `me/messages/${encodeURIComponent(id)}`, {
        params: {
          $select: "id,subject,from,toRecipients,ccRecipients,receivedDateTime,sentDateTime,isRead,hasAttachments,importance,body,conversationId,webLink",
          $expand: "attachments($select=name,contentType,size)",
        },
        headers: { Prefer: 'outlook.body-content-type="text"' },
      });
      const body = m.body?.content ?? "";
      return json({
        ...summary(m),
        to: (m.toRecipients ?? []).map(addr),
        cc: (m.ccRecipients ?? []).map(addr),
        sentDateTime: m.sentDateTime,
        attachments: (m.attachments ?? []).map((a) => ({ name: a.name, contentType: a.contentType, size: a.size })),
        body: body.length > max_body_chars ? `${body.slice(0, max_body_chars)}\n…[truncated, ${body.length} chars total]` : body,
      });
    },
  );

  server.tool(
    "mail_create_draft",
    "Create a draft email in the Drafts folder of the signed-in mailbox. Does NOT send it.",
    {
      to: z.array(z.string().email()).min(1),
      subject: z.string(),
      body_html: z.string().describe("HTML body, e.g. <p>Hello</p>"),
      cc: z.array(z.string().email()).default([]),
      bcc: z.array(z.string().email()).default([]),
    },
    async ({ to, subject, body_html, cc, bcc }) => {
      const r = await request("POST", "me/messages", {
        json: {
          subject,
          body: { contentType: "HTML", content: body_html },
          toRecipients: recipients(to),
          ccRecipients: recipients(cc),
          bccRecipients: recipients(bcc),
        },
      });
      return {
        content: [
          { type: "text", text: JSON.stringify({ id: r.id, subject: r.subject, isDraft: r.isDraft, webLink: r.webLink }, null, 2) },
        ],
      };
    },
  );
}
