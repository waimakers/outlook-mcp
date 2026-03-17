import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

const attendeeSchema = z.union([
  z.string().email(),
  z.object({
    email: z.string().email(),
    type: z.enum(["required", "optional", "resource"]).optional(),
  }),
]);

type Attendee = z.output<typeof attendeeSchema>;

function normalizeAttendees(attendees: Attendee[]) {
  return attendees.map((a) => {
    const email = typeof a === "string" ? a : a.email;
    const type = typeof a === "string" ? "required" : (a.type ?? "required");
    return { emailAddress: { address: email }, type };
  });
}

export const createCreateEventTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: false, readOnlyHint: false },
    description:
      "Create a calendar event in Outlook. Returns event id and webLink. " +
      "Supports attendees, location, body, and Teams meetings. " +
      "Use ISO 8601 datetime format (e.g., '2025-12-10T14:00:00'). " +
      "Set isTeamsMeeting=true to auto-generate a Teams join link.",
    async execute({ subject, startDateTime, endDateTime, attendees, body, location, timeZone = "UTC", isTeamsMeeting = false }: {
      subject: string;
      startDateTime: string;
      endDateTime: string;
      attendees?: Attendee[];
      body?: string;
      location?: string;
      timeZone?: string;
      isTeamsMeeting?: boolean;
    }) {
      const startDate = new Date(startDateTime);
      const endDate = new Date(endDateTime);
      if (Number.isNaN(startDate.getTime()) || Number.isNaN(endDate.getTime())) {
        throw new Error("Invalid date format. Use ISO 8601 (e.g., '2025-12-10T14:00:00')");
      }
      if (endDate <= startDate) throw new Error("End time must be after start time");

      const event: Record<string, unknown> = {
        end: { dateTime: endDateTime, timeZone },
        start: { dateTime: startDateTime, timeZone },
        subject,
      };
      if (isTeamsMeeting) { event.isOnlineMeeting = true; event.onlineMeetingProvider = "teamsForBusiness"; }
      if (body) event.body = { content: body, contentType: "HTML" };
      if (location) event.location = { displayName: location };
      if (attendees?.length) event.attendees = normalizeAttendees(attendees);

      const accessToken = await getAccessToken();
      const response = await fetch("https://graph.microsoft.com/v1.0/me/calendar/events", {
        body: JSON.stringify(event),
        headers: { Authorization: `Bearer ${accessToken}`, "Content-Type": "application/json" },
        method: "POST",
      });

      if (!response.ok) {
        const text = await response.text();
        throw new Error(`Failed to create event: ${response.status} ${response.statusText} — ${text}`);
      }

      const result = (await response.json()) as { id: string; subject: string; webLink: string; onlineMeeting?: { joinUrl: string } };
      return {
        id: result.id,
        message: "Event created successfully",
        subject: result.subject,
        webLink: result.webLink,
        ...(result.onlineMeeting?.joinUrl ? { teamsJoinUrl: result.onlineMeeting.joinUrl } : {}),
      };
    },
    name: "create_event",
    schema: z.object({
      attendees: z.array(attendeeSchema).optional().describe(
        "Attendees as email strings or { email, type } objects. type: required|optional|resource"
      ),
      body: z.string().optional().describe("Event description in HTML"),
      endDateTime: z.string().describe("End datetime ISO 8601 (e.g., 2025-12-10T15:00:00)"),
      isTeamsMeeting: z.boolean().optional().describe("Create Teams meeting with join link (default: false)"),
      location: z.string().optional().describe("Event location"),
      startDateTime: z.string().describe("Start datetime ISO 8601 (e.g., 2025-12-10T14:00:00)"),
      subject: z.string().describe("Event title"),
      timeZone: z.string().optional().describe("Timezone (default: UTC). E.g., 'Europe/Amsterdam'"),
    }),
  });
