import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

export const createSendEmailTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: false, readOnlyHint: false },
    description:
      "Send an email immediately via Outlook. Compose body in HTML. " +
      "⚠️ WARNING: Sends immediately — use create_draft_email if you want to review first. " +
      "Use dryRun=true to preview without sending.",
    async execute({ to, subject, body, cc, dryRun = false }: {
      to: string[];
      subject: string;
      body: string;
      cc?: string[];
      dryRun?: boolean;
    }) {
      if (dryRun) {
        return {
          dryRun: true,
          message: "Preview only — email NOT sent. Set dryRun=false to send.",
          preview: { body: body.slice(0, 500) + (body.length > 500 ? "..." : ""), cc: cc || [], subject, to },
        };
      }

      const accessToken = await getAccessToken();
      const message = {
        message: {
          body: { content: body, contentType: "HTML" },
          subject,
          toRecipients: to.map((email) => ({ emailAddress: { address: email } })),
          ...(cc?.length ? { ccRecipients: cc.map((email) => ({ emailAddress: { address: email } })) } : {}),
        },
      };

      const response = await fetch("https://graph.microsoft.com/v1.0/me/sendMail", {
        body: JSON.stringify(message),
        headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
        method: "POST",
      });

      if (!response.ok) {
        const text = await response.text();
        let errorMsg = `Failed to send email: ${response.status} ${response.statusText}`;
        try {
          const json = JSON.parse(text) as { error?: { message?: string } };
          if (json?.error?.message) errorMsg = `Failed to send email: ${json.error.message}`;
        } catch { /* use default */ }
        throw new Error(errorMsg);
      }

      return { message: "Email sent successfully", success: true };
    },
    name: "send_email",
    schema: z.object({
      body: z.string().describe("HTML email body. Use <p> for paragraphs, <ul><li> for lists."),
      cc: z.array(z.string().email()).optional().describe("CC recipients"),
      dryRun: z.boolean().optional().describe("Preview without sending (default: false)"),
      subject: z.string().describe("Email subject"),
      to: z.array(z.string().email()).min(1).describe("Recipient email addresses"),
    }),
  });
