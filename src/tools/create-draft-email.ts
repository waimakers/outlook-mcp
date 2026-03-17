import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

export const createCreateDraftEmailTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: false, readOnlyHint: false },
    description:
      "Create a new email draft (not a reply — use create_reply_draft for replies). " +
      "Draft is saved in your Drafts folder for review before sending. " +
      "Returns draft id and webLink to open in Outlook.",
    async execute({ to, subject, body, cc, bcc }: {
      to: string[];
      subject: string;
      body: string;
      cc?: string[];
      bcc?: string[];
    }) {
      const accessToken = await getAccessToken();
      const message = {
        body: { content: body, contentType: "HTML" },
        subject,
        toRecipients: to.map((email) => ({ emailAddress: { address: email } })),
        ...(cc?.length ? { ccRecipients: cc.map((email) => ({ emailAddress: { address: email } })) } : {}),
        ...(bcc?.length ? { bccRecipients: bcc.map((email) => ({ emailAddress: { address: email } })) } : {}),
      };

      const response = await fetch("https://graph.microsoft.com/v1.0/me/messages", {
        body: JSON.stringify(message),
        headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
        method: "POST",
      });

      if (!response.ok) {
        const text = await response.text();
        throw new Error(`Failed to create draft: ${response.status} ${response.statusText} — ${text}`);
      }

      const draft = (await response.json()) as { id: string; subject: string; webLink: string };
      return { id: draft.id, message: "Draft created successfully", subject: draft.subject, webLink: draft.webLink };
    },
    name: "create_draft_email",
    schema: z.object({
      bcc: z.array(z.string().email()).optional().describe("BCC recipients"),
      body: z.string().describe("Email body in HTML. Use <p> for paragraphs, <ul><li> for lists."),
      cc: z.array(z.string().email()).optional().describe("CC recipients"),
      subject: z.string().describe("Email subject"),
      to: z.array(z.string().email()).min(1).describe("Recipient email addresses"),
    }),
  });
