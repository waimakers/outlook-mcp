import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

export const createUpdateDraftTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: true, readOnlyHint: false },
    description:
      "Update an existing draft. Safe for: to, cc, bcc recipients, subject. " +
      "⚠️ CAUTION with body: updating body REPLACES it entirely — on reply drafts this REMOVES the quoted original thread. " +
      "Provide at least one field to update.",
    async execute({ messageId, subject, body, to, cc, bcc }: {
      messageId: string;
      subject?: string;
      body?: string;
      to?: string[];
      cc?: string[];
      bcc?: string[];
    }) {
      const updates: Record<string, unknown> = {};
      if (subject !== undefined) updates.subject = subject;
      if (body !== undefined) updates.body = { content: body, contentType: "HTML" };
      if (to !== undefined) updates.toRecipients = to.map((email) => ({ emailAddress: { address: email } }));
      if (cc !== undefined) updates.ccRecipients = cc.map((email) => ({ emailAddress: { address: email } }));
      if (bcc !== undefined) updates.bccRecipients = bcc.map((email) => ({ emailAddress: { address: email } }));

      if (Object.keys(updates).length === 0) throw new Error("Provide at least one field to update.");

      const accessToken = await getAccessToken();
      const response = await fetch(`https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(messageId)}`, {
        body: JSON.stringify(updates),
        headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
        method: "PATCH",
      });

      if (!response.ok) {
        const text = await response.text();
        throw new Error(`Failed to update draft: ${response.status} ${response.statusText} — ${text}`);
      }

      const draft = (await response.json()) as { id: string; subject: string; webLink: string };
      return { id: draft.id, message: "Draft updated successfully", subject: draft.subject, webLink: draft.webLink };
    },
    name: "update_draft",
    schema: z.object({
      bcc: z.array(z.string().email()).optional().describe("Update BCC recipients"),
      body: z.string().optional().describe("Update body (HTML). ⚠️ Replaces entire body on reply drafts."),
      cc: z.array(z.string().email()).optional().describe("Update CC recipients"),
      messageId: z.string().describe("Draft message ID to update"),
      subject: z.string().optional().describe("Update subject"),
      to: z.array(z.string().email()).optional().describe("Update TO recipients"),
    }),
  });
