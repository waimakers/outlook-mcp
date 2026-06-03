import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

export const createCreateReplyDraftTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: false, readOnlyHint: false },
    description:
      "Create a reply draft to an existing email. Preserves the original thread (quoted below your reply). " +
      "Use this instead of create_draft_email when replying to an email. Draft saved in your Drafts folder. " +
      "⚠️ Updating the body later with update_draft will REMOVE the quoted thread.",
    async execute({ messageId, body }: { messageId: string; body?: string }) {
      const accessToken = await getAccessToken();
      const encodedMessageId = encodeURIComponent(messageId);

      const response = await fetch(
        `https://graph.microsoft.com/v1.0/me/messages/${encodedMessageId}/createReply`,
        {
          headers: { Authorization: `Bearer ${accessToken}` },
          method: "POST",
        }
      );

      if (!response.ok) {
        const text = await response.text();
        throw new Error(`Failed to create reply draft: ${response.status} ${response.statusText} — ${text}`);
      }

      let draft = (await response.json()) as {
        body?: { content?: string };
        id: string;
        subject: string;
        webLink: string;
      };

      if (body) {
        const existingBody = draft.body?.content ?? "";
        const updatedBody = existingBody ? `${body}<br><br>${existingBody}` : body;
        const updateResponse = await fetch(
          `https://graph.microsoft.com/v1.0/me/messages/${encodeURIComponent(draft.id)}`,
          {
            body: JSON.stringify({ body: { content: updatedBody, contentType: "HTML" } }),
            headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
            method: "PATCH",
          }
        );
        if (!updateResponse.ok) {
          const text = await updateResponse.text();
          throw new Error(
            `Reply draft was created but adding the reply body failed. ` +
            `Draft id: ${draft.id}; webLink: ${draft.webLink}. ` +
            `Update error: ${updateResponse.status} ${updateResponse.statusText} — ${text}`
          );
        }
        draft = (await updateResponse.json()) as typeof draft;
      }

      return { id: draft.id, message: "Reply draft created successfully", subject: draft.subject, webLink: draft.webLink };
    },
    name: "create_reply_draft",
    schema: z.object({
      body: z.string().optional().describe(
        "Reply body HTML. Use <p> for paragraphs, <ul><li> for lists. Signature not auto-appended in this local version."
      ),
      messageId: z.string().describe("ID of the email to reply to"),
    }),
  });
