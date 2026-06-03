import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

export const createDeleteEventTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: true, idempotentHint: true, readOnlyHint: false },
    description: "Delete (cancel) a calendar event by ID. ⚠️ This permanently removes the event.",
    async execute({ eventId }: { eventId: string }) {
      const accessToken = await getAccessToken();
      const response = await fetch(`https://graph.microsoft.com/v1.0/me/events/${encodeURIComponent(eventId)}`, {
        headers: { Authorization: `Bearer ${accessToken}` },
        method: "DELETE",
      });
      if (!response.ok && response.status !== 204) {
        const text = await response.text();
        throw new Error(`Failed to delete event: ${response.status} ${response.statusText} — ${text}`);
      }
      return { eventId, message: "Event deleted successfully", success: true };
    },
    name: "delete_event",
    schema: z.object({
      eventId: z.string().describe("Event ID to delete"),
    }),
  });
