import { createCreateDraftEmailTool } from "../dist/tools/create-draft-email.js";
import { createCreateEventTool } from "../dist/tools/create-event.js";
import { createCreateReplyDraftTool } from "../dist/tools/create-reply-draft.js";
import { createDeleteEventTool } from "../dist/tools/delete-event.js";
import { createGetEmailTool } from "../dist/tools/get-email.js";
import { createGetEmailsTool } from "../dist/tools/get-emails.js";
import { createGetEventsTool } from "../dist/tools/get-events.js";
import { createSearchEmailsTool } from "../dist/tools/search-emails.js";
import { createSendEmailTool } from "../dist/tools/send-email.js";
import { createUpdateDraftTool } from "../dist/tools/update-draft.js";
import { createUpdateEventTool } from "../dist/tools/update-event.js";

const GRAPH = "https://graph.microsoft.com/v1.0";

function assert(condition, message) {
  if (!condition) throw new Error(message);
}

function assertEqual(actual, expected, message) {
  if (actual !== expected) {
    throw new Error(`${message}: expected ${JSON.stringify(expected)}, got ${JSON.stringify(actual)}`);
  }
}

function assertIncludes(actual, expected, message) {
  if (!String(actual).includes(expected)) {
    throw new Error(`${message}: expected ${JSON.stringify(actual)} to include ${JSON.stringify(expected)}`);
  }
}

function jsonResponse(body, status = 200, statusText = "OK") {
  return new Response(JSON.stringify(body), {
    headers: { "Content-Type": "application/json" },
    status,
    statusText,
  });
}

function textResponse(body, status = 400, statusText = "Bad Request") {
  return new Response(body, { status, statusText });
}

function emptyResponse(status = 204, statusText = "No Content") {
  return new Response(null, { status, statusText });
}

function installFetchMock(...responses) {
  const calls = [];
  globalThis.fetch = async (url, options = {}) => {
    calls.push({ options, url: String(url) });
    const response = responses.shift();
    if (!response) throw new Error(`Unexpected fetch call to ${url}`);
    return typeof response === "function" ? response(url, options) : response;
  };
  return calls;
}

function tokenGetter() {
  let calls = 0;
  const getAccessToken = async () => {
    calls += 1;
    return "test-token";
  };
  getAccessToken.calls = () => calls;
  return getAccessToken;
}

function parseToolJson(result) {
  assert(!result.isError, "tool returned an MCP error");
  return JSON.parse(result.content[0].text);
}

function parseBody(call) {
  return JSON.parse(call.options.body);
}

function assertAuth(call) {
  assertEqual(call.options.headers.Authorization, "Bearer test-token", "Authorization header");
}

async function assertRejects(fn, expectedText) {
  try {
    await fn();
  } catch (error) {
    assertIncludes(error.message, expectedText, "rejection message");
    return;
  }
  throw new Error(`Expected rejection containing ${expectedText}`);
}

{
  const getAccessToken = tokenGetter();
  const calls = installFetchMock();
  const result = parseToolJson(await createSendEmailTool(getAccessToken).execute({
    body: "<p>Hello</p>",
    dryRun: true,
    subject: "Subject",
    to: ["recipient@example.com"],
  }));
  assertEqual(result.dryRun, true, "send_email dryRun flag");
  assertEqual(calls.length, 0, "send_email dryRun must not call fetch");
  assertEqual(getAccessToken.calls(), 0, "send_email dryRun must not request a token");
}

{
  const calls = installFetchMock(jsonResponse({ id: "draft1", subject: "Subject", webLink: "https://outlook/draft1" }, 201, "Created"));
  const result = parseToolJson(await createCreateDraftEmailTool(tokenGetter()).execute({
    bcc: ["bcc@example.com"],
    body: "<p>Hello</p>",
    cc: ["cc@example.com"],
    subject: "Subject",
    to: ["to@example.com"],
  }));
  assertEqual(result.id, "draft1", "create_draft_email result id");
  assertEqual(calls[0].url, `${GRAPH}/me/messages`, "create_draft_email URL");
  assertEqual(calls[0].options.method, "POST", "create_draft_email method");
  assertAuth(calls[0]);
  const body = parseBody(calls[0]);
  assertEqual(body.toRecipients[0].emailAddress.address, "to@example.com", "create_draft_email to recipient");
  assertEqual(body.ccRecipients[0].emailAddress.address, "cc@example.com", "create_draft_email cc recipient");
  assertEqual(body.bccRecipients[0].emailAddress.address, "bcc@example.com", "create_draft_email bcc recipient");
}

{
  const calls = installFetchMock(
    jsonResponse({
      body: { content: "<p>quoted</p>" },
      id: "draft/id==",
      subject: "Re: Subject",
      webLink: "https://outlook/reply",
    }, 201, "Created"),
    jsonResponse({ id: "draft/id==", subject: "Re: Subject", webLink: "https://outlook/reply" })
  );
  const result = parseToolJson(await createCreateReplyDraftTool(tokenGetter()).execute({
    body: "<p>Reply</p>",
    messageId: "message/id==",
  }));
  assertEqual(result.id, "draft/id==", "create_reply_draft result id");
  assertEqual(calls[0].url, `${GRAPH}/me/messages/message%2Fid%3D%3D/createReply`, "create_reply_draft encoded create URL");
  assertEqual(calls[0].options.method, "POST", "create_reply_draft create method");
  assertEqual(calls[1].url, `${GRAPH}/me/messages/draft%2Fid%3D%3D`, "create_reply_draft encoded patch URL");
  const body = parseBody(calls[1]);
  assertEqual(body.body.content, "<p>Reply</p><br><br><p>quoted</p>", "create_reply_draft patch body");
}

{
  installFetchMock(
    jsonResponse({ id: "draft2", subject: "Re: Subject", webLink: "https://outlook/reply2", body: { content: "" } }, 201, "Created"),
    textResponse("patch failed", 500, "Server Error")
  );
  await assertRejects(
    () => createCreateReplyDraftTool(tokenGetter()).execute({ body: "<p>Reply</p>", messageId: "message2" }),
    "Draft id: draft2; webLink: https://outlook/reply2"
  );
}

{
  const calls = installFetchMock(jsonResponse({
    body: { content: "Body" },
    ccRecipients: [{ emailAddress: { address: "cc@example.com" } }],
    conversationId: "conversation1",
    from: { emailAddress: { address: "sender@example.com", name: "Sender" } },
    hasAttachments: false,
    id: "message/id==",
    importance: "normal",
    isRead: true,
    receivedDateTime: "2026-06-02T10:00:00Z",
    sentDateTime: "2026-06-02T09:59:00Z",
    subject: "Subject",
    toRecipients: [{ emailAddress: { address: "to@example.com" } }],
    webLink: "https://outlook/message",
  }));
  const result = parseToolJson(await createGetEmailTool(tokenGetter()).execute({ messageId: "message/id==" }));
  assertEqual(result.id, "message/id==", "get_email result id");
  assertIncludes(calls[0].url, `${GRAPH}/me/messages/message%2Fid%3D%3D`, "get_email encoded URL");
  assertIncludes(calls[0].url, "$select=id,subject,from", "get_email select fields");
  assertEqual(calls[0].options.headers.Prefer, 'outlook.body-content-type="text"', "get_email Prefer header");
}

{
  const calls = installFetchMock(jsonResponse({
    value: [{
      body: { content: "Body" },
      bodyPreview: "Preview",
      flag: { flagStatus: "flagged", dueDateTime: { dateTime: "2026-06-03T00:00:00Z", timeZone: "UTC" } },
      from: { emailAddress: { address: "sender@example.com", name: "Sender" } },
      hasAttachments: false,
      id: "message1",
      importance: "normal",
      isRead: false,
      receivedDateTime: "2026-06-02T10:00:00Z",
      subject: "Subject",
    }],
  }));
  const result = parseToolJson(await createGetEmailsTool(tokenGetter()).execute({
    days: 1,
    flagStatus: "flagged",
    folder: "inbox",
    includeBody: true,
  }));
  assertEqual(result[0].id, "message1", "get_emails result id");
  assertIncludes(calls[0].url, `${GRAPH}/me/mailFolders/inbox/messages`, "get_emails folder URL");
  assertIncludes(calls[0].url, "flag/flagStatus eq 'flagged'", "get_emails flag filter");
  assertEqual(calls[0].options.headers.Prefer, 'outlook.body-content-type="text"', "get_emails Prefer header");
}

{
  const calls = installFetchMock(jsonResponse({
    value: [{
      body: { content: "Body" },
      bodyPreview: "Preview",
      flag: { flagStatus: "flagged" },
      from: { emailAddress: { address: "sender@example.com", name: "Sender" } },
      hasAttachments: false,
      id: "message1",
      importance: "normal",
      isRead: false,
      receivedDateTime: new Date().toISOString(),
      subject: "Subject",
      toRecipients: [{ emailAddress: { address: "to@example.com" } }],
    }],
  }));
  const result = parseToolJson(await createSearchEmailsTool(tokenGetter()).execute({
    flagStatus: "flagged",
    folder: "sent",
    from: "sender@example.com",
    includeBody: true,
    keywords: "contract",
    limit: 5,
  }));
  assertEqual(result.resultCount, 1, "search_emails result count");
  const url = new URL(calls[0].url);
  assertIncludes(url.href, "/me/mailFolders/sentitems/messages", "search_emails folder URL");
  assertIncludes(url.searchParams.get("$search"), "from:sender@example.com", "search_emails search query");
  assertIncludes(url.searchParams.get("$search"), "contract", "search_emails keyword query");
  assertEqual(calls[0].options.headers.ConsistencyLevel, "eventual", "search_emails consistency header");
  assertEqual(calls[0].options.headers.Prefer, 'outlook.body-content-type="text"', "search_emails Prefer header");
}

{
  const calls = installFetchMock(jsonResponse({ value: [{ id: "event1" }] }));
  const result = parseToolJson(await createGetEventsTool(tokenGetter()).execute({
    endDate: "2026-06-03T00:00:00+02:00",
    limit: 10,
    startDate: "2026-06-02T00:00:00+02:00",
  }));
  assertEqual(result[0].id, "event1", "get_events result id");
  const url = new URL(calls[0].url);
  assertEqual(url.origin + url.pathname, `${GRAPH}/me/calendarView`, "get_events calendarView URL");
  assertEqual(url.searchParams.get("$top"), "10", "get_events top");
  assertEqual(url.searchParams.get("$orderby"), "start/dateTime", "get_events orderby");
  assert(url.searchParams.get("startDateTime"), "get_events startDateTime");
}

{
  await assertRejects(
    () => createCreateEventTool(tokenGetter()).execute({
      endDateTime: "2026-06-02T09:00:00",
      startDateTime: "2026-06-02T10:00:00",
      subject: "Invalid",
    }),
    "End time must be after start time"
  );

  const calls = installFetchMock(jsonResponse({
    id: "event1",
    onlineMeeting: { joinUrl: "https://teams/join" },
    subject: "Meeting",
    webLink: "https://outlook/event",
  }, 201, "Created"));
  const result = parseToolJson(await createCreateEventTool(tokenGetter()).execute({
    attendees: ["required@example.com", { email: "optional@example.com", type: "optional" }],
    body: "<p>Agenda</p>",
    endDateTime: "2026-06-02T11:00:00",
    isTeamsMeeting: true,
    location: "Office",
    startDateTime: "2026-06-02T10:00:00",
    subject: "Meeting",
    timeZone: "Europe/Amsterdam",
  }));
  assertEqual(result.teamsJoinUrl, "https://teams/join", "create_event Teams URL");
  assertEqual(calls[0].url, `${GRAPH}/me/calendar/events`, "create_event URL");
  const body = parseBody(calls[0]);
  assertEqual(body.onlineMeetingProvider, "teamsForBusiness", "create_event Teams provider");
  assertEqual(body.attendees[1].type, "optional", "create_event attendee type");
}

{
  const calls = installFetchMock(jsonResponse({ id: "draft/id==", subject: "Updated", webLink: "https://outlook/draft" }));
  const result = parseToolJson(await createUpdateDraftTool(tokenGetter()).execute({
    body: "<p>Updated</p>",
    messageId: "draft/id==",
    to: ["new@example.com"],
  }));
  assertEqual(result.id, "draft/id==", "update_draft result id");
  assertEqual(calls[0].url, `${GRAPH}/me/messages/draft%2Fid%3D%3D`, "update_draft encoded URL");
  assertEqual(calls[0].options.method, "PATCH", "update_draft method");
  const body = parseBody(calls[0]);
  assertEqual(body.toRecipients[0].emailAddress.address, "new@example.com", "update_draft recipient");
}

{
  const calls = installFetchMock(jsonResponse({ id: "event/id==", subject: "Updated", webLink: "https://outlook/event" }));
  const result = parseToolJson(await createUpdateEventTool(tokenGetter()).execute({
    attendees: [{ email: "required@example.com", type: "required" }],
    endDateTime: "2026-06-02T12:00:00",
    eventId: "event/id==",
    location: "Room",
    startDateTime: "2026-06-02T11:00:00",
    subject: "Updated",
    timeZone: "Europe/Amsterdam",
  }));
  assertEqual(result.id, "event/id==", "update_event result id");
  assertEqual(calls[0].url, `${GRAPH}/me/events/event%2Fid%3D%3D`, "update_event encoded URL");
  const body = parseBody(calls[0]);
  assertEqual(body.start.timeZone, "Europe/Amsterdam", "update_event timezone");
  assertEqual(body.attendees[0].emailAddress.address, "required@example.com", "update_event attendee");
}

{
  const calls = installFetchMock(emptyResponse());
  const result = parseToolJson(await createDeleteEventTool(tokenGetter()).execute({ eventId: "event/id==" }));
  assertEqual(result.success, true, "delete_event success");
  assertEqual(calls[0].url, `${GRAPH}/me/events/event%2Fid%3D%3D`, "delete_event encoded URL");
  assertEqual(calls[0].options.method, "DELETE", "delete_event method");
}

{
  assert(createGetEmailTool(tokenGetter()).schema.safeParse({ messageIds: [] }).success === false, "get_email rejects empty messageIds");
  assert(createSearchEmailsTool(tokenGetter()).schema.safeParse({ keywords: "" }).success === false, "search_emails rejects empty keyword criteria");
  assert(createUpdateDraftTool(tokenGetter()).schema.safeParse({ messageId: "draft", to: ["bad-email"] }).success === false, "update_draft rejects invalid email");
  assert(createUpdateEventTool(tokenGetter()).schema.safeParse({ attendees: [{ type: "required" }], eventId: "event" }).success === false, "update_event rejects attendee without email");
}

console.log("Mock Graph tests passed");
