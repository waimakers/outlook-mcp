import { spawn } from "node:child_process";
import { once } from "node:events";

const child = spawn(process.execPath, ["dist/index.js"], {
  env: {
    ...process.env,
    AZURE_CLIENT_ID: "00000000-0000-0000-0000-000000000000",
  },
  stdio: ["pipe", "pipe", "pipe"],
});

const stdoutChunks = [];
const stderrChunks = [];
child.stdout.on("data", (chunk) => stdoutChunks.push(chunk));
child.stderr.on("data", (chunk) => stderrChunks.push(chunk));

const messages = [
  {
    jsonrpc: "2.0",
    id: 1,
    method: "initialize",
    params: {
      capabilities: {},
      clientInfo: { name: "smoke-test", version: "0.0.0" },
      protocolVersion: "2024-11-05",
    },
  },
  { jsonrpc: "2.0", method: "notifications/initialized", params: {} },
  { jsonrpc: "2.0", id: 2, method: "tools/list", params: {} },
  {
    jsonrpc: "2.0",
    id: 3,
    method: "tools/call",
    params: {
      name: "send_email",
      arguments: {
        to: ["recipient@example.com"],
        subject: "Smoke test",
        body: "<p>Smoke test</p>",
        dryRun: true,
      },
    },
  },
];

for (const message of messages) {
  child.stdin.write(`${JSON.stringify(message)}\n`);
}
child.stdin.end();

const [code] = await once(child, "close");
if (code !== 0) {
  throw new Error(`MCP server exited with code ${code}: ${Buffer.concat(stderrChunks).toString("utf-8")}`);
}

const responses = Buffer.concat(stdoutChunks)
  .toString("utf-8")
  .trim()
  .split("\n")
  .filter(Boolean)
  .map((line) => JSON.parse(line));

const tools = responses.find((response) => response.id === 2)?.result?.tools;
if (!Array.isArray(tools)) throw new Error("tools/list did not return tools");

const byName = new Map(tools.map((tool) => [tool.name, tool]));
for (const requiredTool of ["send_email", "update_draft", "update_event", "create_draft_email"]) {
  if (!byName.has(requiredTool)) throw new Error(`Missing tool: ${requiredTool}`);
}

if (byName.get("update_draft").annotations?.destructiveHint !== true) {
  throw new Error("update_draft must be advertised as destructive");
}
if (byName.get("update_event").annotations?.destructiveHint !== true) {
  throw new Error("update_event must be advertised as destructive");
}

const createDraftTo = byName.get("create_draft_email").inputSchema.properties.to;
if (createDraftTo.minItems !== 1) throw new Error("create_draft_email.to must advertise minItems=1");
if (createDraftTo.items?.format !== "email") throw new Error("create_draft_email.to must advertise email item format");

for (const tool of tools) {
  const schema = tool.inputSchema;
  if (schema?.type !== "object") throw new Error(`${tool.name} inputSchema must be a root object`);
  for (const forbiddenKeyword of ["anyOf", "oneOf", "allOf", "enum", "not"]) {
    if (Object.prototype.hasOwnProperty.call(schema, forbiddenKeyword)) {
      throw new Error(`${tool.name} inputSchema must not use root-level ${forbiddenKeyword}`);
    }
  }
}

const getEmailSchema = byName.get("get_email").inputSchema;
if (getEmailSchema.properties.messageIds.minItems !== 1) {
  throw new Error("get_email must advertise non-empty messageIds");
}

const searchSchema = byName.get("search_emails").inputSchema;
if (searchSchema.properties.keywords.minLength !== 1) {
  throw new Error("search_emails must advertise non-empty criteria");
}

const sendEmail = responses.find((response) => response.id === 3);
if (sendEmail?.error || sendEmail?.result?.isError) throw new Error("send_email dryRun call failed");
if (!sendEmail?.result?.content?.[0]?.text?.includes('"dryRun": true')) {
  throw new Error("send_email dryRun response did not include dryRun preview");
}

console.log("Smoke test passed");
