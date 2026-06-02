import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

export const createUpdateEventTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: true, readOnlyHint: false },
    description: "Update an existing calendar event. Provide at least one field to update. All fields are optional.",
    async execute({ eventId, subject, startDateTime, endDateTime, body, location, timeZone, attendees }: {
      eventId: string;
      subject?: string;
      startDateTime?: string;
      endDateTime?: string;
      body?: string;
      location?: string;
      timeZone?: string;
      attendees?: Array<string | { email: string; type?: "required" | "optional" | "resource" }>;
    }) {
      const updates: Record<string, unknown> = {};
      if (subject !== undefined) updates.subject = subject;
      if (body !== undefined) updates.body = { content: body, contentType: "HTML" };
      if (location !== undefined) updates.location = { displayName: location };
      if (startDateTime !== undefined) updates.start = { dateTime: startDateTime, timeZone: timeZone ?? "UTC" };
      if (endDateTime !== undefined) updates.end = { dateTime: endDateTime, timeZone: timeZone ?? "UTC" };
      if (attendees !== undefined) {
        updates.attendees = attendees.map((a) => {
          const email = typeof a === "string" ? a : a.email;
          const type = typeof a === "string" ? "required" : (a.type ?? "required");
          return { emailAddress: { address: email }, type };
        });
      }
      if (Object.keys(updates).length === 0) throw new Error("Provide at least one field to update.");

      const accessToken = await getAccessToken();
      const response = await fetch(`https://graph.microsoft.com/v1.0/me/events/${encodeURIComponent(eventId)}`, {
        body: JSON.stringify(updates),
        headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
        method: "PATCH",
      });
      if (!response.ok) {
        const text = await response.text();
        throw new Error(`Failed to update event: ${response.status} ${response.statusText} — ${text}`);
      }
      const result = (await response.json()) as { id: string; subject: string; webLink: string };
      return { id: result.id, message: "Event updated successfully", subject: result.subject, webLink: result.webLink };
    },
    name: "update_event",
    schema: z.object({
      attendees: z.array(z.union([z.string().email(), z.object({ email: z.string().email(), type: z.enum(["required", "optional", "resource"]).optional() })])).optional(),
      body: z.string().optional().describe("Updated description (HTML)"),
      endDateTime: z.string().optional().describe("Updated end datetime (ISO 8601)"),
      eventId: z.string().describe("Event ID to update"),
      location: z.string().optional().describe("Updated location"),
      startDateTime: z.string().optional().describe("Updated start datetime (ISO 8601)"),
      subject: z.string().optional().describe("Updated subject"),
      timeZone: z.string().optional().describe("Timezone for start/end (default: UTC)"),
    }),
  });
