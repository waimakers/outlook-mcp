import { z } from "zod";
import { createTool, type AccessTokenGetter } from "../types.js";

const EVENT_SELECT_FIELDS = [
  "id", "subject", "bodyPreview", "start", "end", "location",
  "attendees", "organizer", "isAllDay", "isCancelled", "showAs",
  "importance", "isOnlineMeeting", "onlineMeetingProvider",
  "webLink", "categories", "responseStatus", "recurrence",
].join(",");

function parseDateRange(pastDays: number, futureDays: number, startInput?: string, endInput?: string) {
  if (startInput && endInput) {
    const s = new Date(startInput);
    const e = new Date(endInput);
    if (Number.isNaN(s.getTime()) || Number.isNaN(e.getTime())) throw new Error("Invalid date format. Use ISO 8601.");
    if (s > e) throw new Error("startDate must be before endDate");
    return { startDate: s, endDate: e };
  }
  const now = new Date();
  now.setHours(0, 0, 0, 0);
  const startDate = new Date(now);
  startDate.setDate(now.getDate() - pastDays);
  const endDate = new Date(now);
  endDate.setDate(now.getDate() + futureDays);
  return { startDate, endDate };
}

export const createGetEventsTool = (getAccessToken: AccessTokenGetter) =>
  createTool({
    annotations: { destructiveHint: false, idempotentHint: true, readOnlyHint: true },
    description:
      "Get calendar events. Returns: id, subject, bodyPreview, start, end, location, attendees, organizer, isAllDay, isCancelled, webLink. " +
      "Use pastDays/futureDays for relative ranges, or startDate/endDate for absolute ranges (ISO 8601). " +
      "Today: pastDays=0, futureDays=1.",
    async execute({ pastDays = 7, futureDays = 7, startDate, endDate, limit = 100 }: {
      pastDays?: number;
      futureDays?: number;
      startDate?: string;
      endDate?: string;
      limit?: number;
    }) {
      const accessToken = await getAccessToken();
      const { startDate: start, endDate: end } = parseDateRange(pastDays, futureDays, startDate, endDate);
      const pageSize = Math.min(limit, 100);

      const firstPageUrl = new URL("https://graph.microsoft.com/v1.0/me/calendarView");
      firstPageUrl.searchParams.set("startDateTime", start.toISOString());
      firstPageUrl.searchParams.set("endDateTime", end.toISOString());
      firstPageUrl.searchParams.set("$select", EVENT_SELECT_FIELDS);
      firstPageUrl.searchParams.set("$top", String(pageSize));
      firstPageUrl.searchParams.set("$orderby", "start/dateTime");

      let url: string | undefined = firstPageUrl.toString();
      const allEvents: unknown[] = [];
      while (url && allEvents.length < limit) {
        const response = await fetch(url, { headers: { Authorization: `Bearer ${accessToken}` } });
        if (!response.ok) {
          const text = await response.text();
          throw new Error(`Failed to fetch events: ${response.status} ${response.statusText} — ${text}`);
        }
        const data = (await response.json()) as { value: unknown[]; "@odata.nextLink"?: string };
        const remaining = limit - allEvents.length;
        allEvents.push(...data.value.slice(0, remaining));
        url = allEvents.length < limit ? data["@odata.nextLink"] : undefined;
      }
      return allEvents;
    },
    name: "get_events",
    schema: z.object({
      endDate: z.string().optional().describe("Absolute end date (ISO 8601). Use with startDate."),
      futureDays: z.number().int().min(0).max(1825).optional().describe("Days forward (default: 7)"),
      limit: z.number().int().min(1).max(1000).optional().describe("Max events (default: 100)"),
      pastDays: z.number().int().min(0).max(1825).optional().describe("Days back (default: 7)"),
      startDate: z.string().optional().describe("Absolute start date (ISO 8601). Use with endDate."),
    }),
  });
