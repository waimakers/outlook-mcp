import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

interface GraphEmail {
  id: string;
  subject: string;
  from: { emailAddress: { name: string; address: string } };
  receivedDateTime: string;
  bodyPreview: string;
  body?: { contentType: string; content: string };
  isRead: boolean;
  hasAttachments: boolean;
  importance: string;
  flag?: {
    flagStatus: "notFlagged" | "flagged" | "complete";
    dueDateTime?: { dateTime: string; timeZone: string };
  };
}

interface GraphApiResponse {
  value: GraphEmail[];
  "@odata.nextLink"?: string;
}

type FolderType = "inbox" | "sent" | "drafts" | "all";

const FOLDER_ENDPOINTS: Record<FolderType, string> = {
  all: "https://graph.microsoft.com/v1.0/me/messages",
  drafts: "https://graph.microsoft.com/v1.0/me/mailFolders/drafts/messages",
  inbox: "https://graph.microsoft.com/v1.0/me/mailFolders/inbox/messages",
  sent: "https://graph.microsoft.com/v1.0/me/mailFolders/sentitems/messages",
};

async function fetchWithRetry(url: string, headers: Record<string, string>, maxRetries = 3): Promise<Response> {
  for (let attempt = 0; attempt < maxRetries; attempt++) {
    const response = await fetch(url, { headers });
    if (response.status === 429) {
      const retryAfter = Number.parseInt(response.headers.get("Retry-After") || "5", 10);
      await new Promise((resolve) => setTimeout(resolve, retryAfter * 1000));
      continue;
    }
    if (!response.ok) throw new Error(`Failed to fetch emails: ${response.status} ${response.statusText}`);
    return response;
  }
  throw new Error(`Max retries exceeded due to rate limiting`);
}

function transformEmail(email: GraphEmail, includeBody: boolean) {
  const base = {
    flagDueDate: email.flag?.dueDateTime?.dateTime,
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
  };
  if (includeBody) return { ...base, body: email.body?.content || "" };
  return base;
}

async function fetchEmailsForDateRange(
  startDate: Date,
  endDate: Date,
  folder: FolderType,
  includeBody: boolean,
  accessToken: string,
  flagStatus?: "flagged" | "notFlagged" | "complete"
) {
  const baseUrl = FOLDER_ENDPOINTS[folder];
  const filterParts = [
    `receivedDateTime ge ${startDate.toISOString()} and receivedDateTime le ${endDate.toISOString()}`,
  ];
  if (flagStatus) filterParts.push(`flag/flagStatus eq '${flagStatus}'`);

  const selectFields = ["id", "subject", "from", "receivedDateTime", "bodyPreview",
    ...(includeBody ? ["body"] : []), "isRead", "hasAttachments", "importance", "flag"].join(",");

  let url = `${baseUrl}?$filter=${filterParts.join(" and ")}&$select=${selectFields}&$top=100&$orderby=receivedDateTime desc`;
  const headers: Record<string, string> = { Authorization: `Bearer ${accessToken}` };
  if (includeBody) headers.Prefer = 'outlook.body-content-type="text"';

  const emails = [];
  while (url) {
    const response = await fetchWithRetry(url, headers);
    const data = (await response.json()) as GraphApiResponse;
    for (const email of data.value || []) emails.push(transformEmail(email, includeBody));
    url = data["@odata.nextLink"] || "";
  }
  return emails;
}

export const createGetEmailsTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: true, readOnlyHint: true },
    description:
      "Get emails from past X days (default: 7). Folder: inbox/sent/drafts/all. " +
      "Returns: id, subject, from, fromEmail, receivedDateTime, preview, isRead, hasAttachments, importance. " +
      "Set includeBody=true for full content. Use the returned id with get_email for details. " +
      "⚠️ RATE LIMIT: Call email tools sequentially, not in parallel.",
    async execute({ days = 7, folder = "inbox", includeBody = false, flagStatus }: {
      days?: number;
      folder?: FolderType;
      includeBody?: boolean;
      flagStatus?: "flagged" | "notFlagged" | "complete";
    }) {
      const accessToken = await getAccessToken();
      const msPerDay = 24 * 60 * 60 * 1000;
      const endDate = new Date();
      const startDate = new Date(endDate.getTime() - (days - 1) * msPerDay);
      startDate.setUTCHours(0, 0, 0, 0);
      return fetchEmailsForDateRange(startDate, endDate, folder, includeBody, accessToken, flagStatus);
    },
    name: "get_emails",
    schema: z.object({
      days: z.number().int().min(1).max(1825).optional().describe("Days in past (default: 7, max: 1825)"),
      flagStatus: z.enum(["flagged", "notFlagged", "complete"]).optional().describe("Filter by flag status"),
      folder: z.enum(["inbox", "sent", "drafts", "all"]).optional().describe("Folder (default: inbox)"),
      includeBody: z.boolean().optional().describe("Include full body text (default: false)"),
    }),
  });
