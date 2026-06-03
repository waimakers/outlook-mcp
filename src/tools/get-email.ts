import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

interface GraphEmailDetail {
  id: string;
  subject: string;
  from: { emailAddress: { name: string; address: string } };
  toRecipients: Array<{ emailAddress: { name: string; address: string } }>;
  ccRecipients: Array<{ emailAddress: { name: string; address: string } }>;
  receivedDateTime: string;
  sentDateTime: string;
  body: { contentType: string; content: string };
  isRead: boolean;
  hasAttachments: boolean;
  importance: string;
  conversationId: string;
  webLink: string;
}

const SELECT_FIELDS = [
  "id", "subject", "from", "toRecipients", "ccRecipients",
  "receivedDateTime", "sentDateTime", "body", "isRead",
  "hasAttachments", "importance", "conversationId", "webLink",
].join(",");

async function fetchSingleEmail(accessToken: string, messageId: string) {
  const url = `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(messageId)}?$select=${SELECT_FIELDS}`;
  const response = await fetch(url, {
    headers: {
      Authorization: `Bearer ${accessToken}`,
      Prefer: 'outlook.body-content-type="text"',
    },
  });
  if (!response.ok) {
    throw new Error(`Failed to fetch email ${messageId}: ${response.status} ${response.statusText}`);
  }
  const email = (await response.json()) as GraphEmailDetail;
  return {
    body: email.body?.content || "",
    cc: (email.ccRecipients || []).map((r) => r.emailAddress?.address || ""),
    conversationId: email.conversationId,
    from: email.from?.emailAddress?.name || "Unknown",
    fromEmail: email.from?.emailAddress?.address || "",
    hasAttachments: email.hasAttachments,
    id: email.id,
    importance: email.importance,
    isRead: email.isRead,
    receivedDateTime: email.receivedDateTime,
    sentDateTime: email.sentDateTime,
    subject: email.subject || "(No subject)",
    to: (email.toRecipients || []).map((r) => r.emailAddress?.address || ""),
    webLink: email.webLink,
  };
}

export const createGetEmailTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: true, readOnlyHint: true },
    description:
      "Get full details of one or more emails by ID. Returns: id, subject, from, fromEmail, to, cc, " +
      "receivedDateTime, sentDateTime, body (full plain text), isRead, hasAttachments, importance, conversationId, webLink. " +
      "Use messageIds to batch fetch multiple emails in one call. " +
      "⚠️ RATE LIMIT: Call email tools sequentially, not in parallel.",
    async execute({ messageId, messageIds }: { messageId?: string; messageIds?: string[] }) {
      const accessToken = await getAccessToken();
      const ids = [...(messageId ? [messageId] : []), ...(messageIds || [])];
      if (ids.length === 0) throw new Error("Provide messageId or messageIds");
      const unique = [...new Set(ids)];
      const emails = await Promise.all(unique.map((id) => fetchSingleEmail(accessToken, id)));
      return unique.length === 1 ? emails[0] : emails;
    },
    name: "get_email",
    schema: z.object({
      messageId: z.string().optional().describe("Single email ID"),
      messageIds: z.array(z.string()).min(1).optional().describe("Array of email IDs for batch fetch"),
    }),
  });
