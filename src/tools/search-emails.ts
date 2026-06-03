import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

interface GraphEmail {
  id: string;
  subject: string;
  from: { emailAddress: { name: string; address: string } };
  toRecipients: Array<{ emailAddress: { name: string; address: string } }>;
  receivedDateTime: string;
  bodyPreview: string;
  body?: { contentType: string; content: string };
  isRead: boolean;
  hasAttachments: boolean;
  importance: string;
  flag?: { flagStatus: "notFlagged" | "flagged" | "complete" };
}

interface GraphApiResponse {
  value: GraphEmail[];
  "@odata.nextLink"?: string;
}

const FOLDER_ENDPOINTS: Record<string, string> = {
  all: "https://graph.microsoft.com/v1.0/me/messages",
  drafts: "https://graph.microsoft.com/v1.0/me/mailFolders/drafts/messages",
  inbox: "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages",
  sent: "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages",
};

export const createSearchEmailsTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: true, readOnlyHint: true },
    description:
      "Search emails by sender, recipient, subject, or keywords. " +
      "Criteria: from (sender email/name), to (recipient), subject, keywords (full-text). " +
      "Returns: id, subject, from, fromEmail, to, receivedDateTime, preview, isRead, hasAttachments. " +
      "Set includeBody=true for full content. Use id with get_email for details. " +
      "⚠️ RATE LIMIT: Call email tools sequentially, not in parallel.",
    async execute({ from, to, subject, keywords, folder = "all", days = 30, limit = 50, includeBody = false, flagStatus }: {
      from?: string;
      to?: string;
      subject?: string;
      keywords?: string;
      folder?: string;
      days?: number;
      limit?: number;
      includeBody?: boolean;
      flagStatus?: "flagged" | "notFlagged" | "complete";
    }) {
      if (!(from || to || subject || keywords)) {
        throw new Error("Provide at least one of: from, to, subject, keywords");
      }

      const startDate = new Date();
      startDate.setDate(startDate.getDate() - days);

      const selectFields = ["id", "subject", "from", "toRecipients", "receivedDateTime",
        "bodyPreview", ...(includeBody ? ["body"] : []), "isRead", "hasAttachments", "importance", "flag"].join(",");

      const searchParts: string[] = [];
      if (from) searchParts.push(`from:${from}`);
      if (to) searchParts.push(`to:${to}`);
      if (subject) searchParts.push(`subject:${subject}`);
      if (keywords) searchParts.push(keywords);
      const searchQuery = searchParts.join(" AND ");

      const accessToken = await getAccessToken();
      const baseUrl = FOLDER_ENDPOINTS[folder] || FOLDER_ENDPOINTS.all;
      let url = `${baseUrl}?$search="${encodeURIComponent(searchQuery)}"&$select=${selectFields}&$top=${Math.min(limit * 2, 200)}`;

      const headers: Record<string, string> = {
        Authorization: `Bearer ${accessToken}`,
        ConsistencyLevel: "eventual",
      };
      if (includeBody) headers.Prefer = 'outlook.body-content-type="text"';

      const allEmails: unknown[] = [];
      while (url && allEmails.length < limit) {
        const response = await fetch(url, { headers });
        if (!response.ok) {
          const text = await response.text();
          throw new Error(`Failed to search emails: ${response.status} ${response.statusText} — ${text.slice(0, 200)}`);
        }
        const data = (await response.json()) as GraphApiResponse;
        for (const email of data.value) {
          if (allEmails.length >= limit) break;
          if (new Date(email.receivedDateTime) < startDate) continue;
          if (flagStatus && (email.flag?.flagStatus ?? "notFlagged") !== flagStatus) continue;
          const base = {
            flagStatus: email.flag?.flagStatus ?? "notFlagged",
            from: email.from?.emailAddress?.name || "Unknown",
            fromEmail: email.from?.emailAddress?.address || "",
            hasAttachments: email.hasAttachments,
            id: email.id,
            importance: email.importance,
            isRead: email.isRead,
            preview: email.bodyPreview || "",
            receivedDateTime: email.receivedDateTime,
            subject: email.subject || "(No subject)",
            to: (email.toRecipients || []).map((r) => r.emailAddress?.address || ""),
          };
          allEmails.push(includeBody ? { ...base, body: email.body?.content || "" } : base);
        }
        url = allEmails.length < limit ? data["@odata.nextLink"] || "" : "";
      }

      return { emails: allEmails, resultCount: allEmails.length };
    },
    name: "search_emails",
    schema: z.object({
      days: z.number().int().min(1).max(365).optional().describe("Days back (default: 30)"),
      flagStatus: z.enum(["flagged", "notFlagged", "complete"]).optional(),
      folder: z.enum(["inbox", "sent", "drafts", "all"]).optional().describe("Folder (default: all)"),
      from: z.string().min(1).optional().describe("Sender email or name (partial match)"),
      includeBody: z.boolean().optional().describe("Include full body (default: false)"),
      keywords: z.string().min(1).optional().describe("Full-text keyword search"),
      limit: z.number().int().min(1).max(200).optional().describe("Max results (default: 50)"),
      subject: z.string().min(1).optional().describe("Subject text (partial match)"),
      to: z.string().min(1).optional().describe("Recipient email or name (partial match)"),
    }),
  });
