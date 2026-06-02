#!/usr/bin/env node
/**
 * Outlook MCP — local server for Microsoft Outlook via Microsoft Graph API.
 * Authentication: Azure device-code flow (no redirect URL needed).
 * Transport: stdio (for use with Claude Desktop, Cursor, etc.)
 *
 * Setup: See README.md
 */
import { Server } from "@modelcontextprotocol/sdk/server/index.js";
import { StdioServerTransport } from "@modelcontextprotocol/sdk/server/stdio.js";
import {
  CallToolRequestSchema,
  ListToolsRequestSchema,
} from "@modelcontextprotocol/sdk/types.js";
import { readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
import { z } from "zod";

import { createTokenGetter } from "./auth.js";
import { createCreateDraftEmailTool } from "./tools/create-draft-email.js";
import { createCreateEventTool } from "./tools/create-event.js";
import { createCreateReplyDraftTool } from "./tools/create-reply-draft.js";
import { createDeleteEventTool } from "./tools/delete-event.js";
import { createGetEmailTool } from "./tools/get-email.js";
import { createGetEmailsTool } from "./tools/get-emails.js";
import { createGetEventsTool } from "./tools/get-events.js";
import { createSearchEmailsTool } from "./tools/search-emails.js";
import { createSendEmailTool } from "./tools/send-email.js";
import { createUpdateDraftTool } from "./tools/update-draft.js";
import { createUpdateEventTool } from "./tools/update-event.js";

// ---------------------------------------------------------------------------
// Load config from .env (manual parse — no dotenv dependency)
// ---------------------------------------------------------------------------
function loadEnv(): { clientId: string; tenantId: string } {
  const envPath = resolve(dirname(fileURLToPath(import.meta.url)), "../.env");
  try {
    const lines = readFileSync(envPath, "utf-8").split("\n");
    for (const line of lines) {
      const trimmed = line.trim();
      if (!trimmed || trimmed.startsWith("#")) continue;
      const eqIdx = trimmed.indexOf("=");
      if (eqIdx === -1) continue;
      const key = trimmed.slice(0, eqIdx).trim();
      const value = trimmed.slice(eqIdx + 1).trim().replace(/^["']|["']$/g, "");
      process.env[key] = value;
    }
  } catch {
    // .env not found — fall through, will use existing env vars
  }

  const clientId = process.env.AZURE_CLIENT_ID;
  const tenantId = process.env.AZURE_TENANT_ID ?? "common";

  if (!clientId) {
    process.stderr.write(
      "\nERROR: AZURE_CLIENT_ID is not set.\n" +
      "Copy .env.example to .env and fill in your Azure app client ID.\n" +
      "See README.md for setup instructions.\n\n"
    );
    process.exit(1);
  }

  return { clientId, tenantId };
}

// ---------------------------------------------------------------------------
// Main
// ---------------------------------------------------------------------------
async function main() {
  const { clientId, tenantId } = loadEnv();

  // Create a token getter that handles auth and caching
  const getAccessToken = createTokenGetter(clientId, tenantId);

  // Register all tools
  const tools = [
    createGetEmailsTool(getAccessToken),
    createSearchEmailsTool(getAccessToken),
    createGetEmailTool(getAccessToken),
    createCreateDraftEmailTool(getAccessToken),
    createCreateReplyDraftTool(getAccessToken),
    createUpdateDraftTool(getAccessToken),
    createSendEmailTool(getAccessToken),
    createGetEventsTool(getAccessToken),
    createCreateEventTool(getAccessToken),
    createUpdateEventTool(getAccessToken),
    createDeleteEventTool(getAccessToken),
  ];

  const toolMap = new Map(tools.map((t) => [t.name, t]));

  // Create the MCP server
  const server = new Server(
    { name: "outlook-mcp", version: "1.0.0" },
    { capabilities: { tools: {} } }
  );

  // List tools handler
  server.setRequestHandler(ListToolsRequestSchema, () => ({
    tools: tools.map((t) => ({
      annotations: t.annotations,
      description: t.description,
      inputSchema: buildToolInputSchema(t.name, t.schema),
      name: t.name,
    })),
  }));

  // Call tool handler
  server.setRequestHandler(CallToolRequestSchema, async (request) => {
    const tool = toolMap.get(request.params.name);
    if (!tool) {
      return {
        content: [{ text: `Unknown tool: ${request.params.name}`, type: "text" as const }],
        isError: true,
      };
    }

    try {
      const args = tool.schema.parse(request.params.arguments ?? {});
      return await tool.execute(args);
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error);
      return {
        content: [{ text: `Error: ${message}`, type: "text" as const }],
        isError: true,
      };
    }
  });

  // Start stdio transport
  const transport = new StdioServerTransport();
  await server.connect(transport);

  process.stderr.write("Outlook MCP server started (stdio transport)\n");
}

// ---------------------------------------------------------------------------
// Minimal Zod → JSON Schema converter (handles common types)
// ---------------------------------------------------------------------------
function buildToolInputSchema(name: string, schema: z.ZodObject<z.ZodRawShape>): Record<string, unknown> {
  const result = zodObjectToJsonSchema(schema);
  const anyOfByTool: Record<string, Array<{ required: string[] }>> = {
    get_email: [{ required: ["messageId"] }, { required: ["messageIds"] }],
    search_emails: [
      { required: ["from"] },
      { required: ["to"] },
      { required: ["subject"] },
      { required: ["keywords"] },
    ],
    update_draft: [
      { required: ["subject"] },
      { required: ["body"] },
      { required: ["to"] },
      { required: ["cc"] },
      { required: ["bcc"] },
    ],
    update_event: [
      { required: ["subject"] },
      { required: ["startDateTime"] },
      { required: ["endDateTime"] },
      { required: ["body"] },
      { required: ["location"] },
      { required: ["attendees"] },
    ],
  };
  if (anyOfByTool[name]) result.anyOf = anyOfByTool[name];
  return result;
}

function zodObjectToJsonSchema(schema: z.ZodObject<z.ZodRawShape>): Record<string, unknown> {
  const properties: Record<string, unknown> = {};
  const required: string[] = [];

  for (const [key, field] of Object.entries(schema.shape)) {
    const zodField = field as z.ZodTypeAny;
    properties[key] = zodToJsonSchema(zodField);
    if (!(zodField instanceof z.ZodOptional)) {
      required.push(key);
    }
  }

  return {
    additionalProperties: false,
    properties,
    required: required.length > 0 ? required : undefined,
    type: "object",
  };
}

function zodToJsonSchema(schema: z.ZodTypeAny): Record<string, unknown> {
  if (schema instanceof z.ZodOptional) {
    const result = zodToJsonSchema(schema.unwrap());
    if (schema.description && !result.description) result.description = schema.description;
    return result;
  }
  if (schema instanceof z.ZodString) {
    const result: Record<string, unknown> = { type: "string" };
    for (const check of schema._def.checks) {
      if (check.kind === "email") result.format = "email";
      if (check.kind === "min") result.minLength = check.value;
      if (check.kind === "max") result.maxLength = check.value;
    }
    const desc = schema.description;
    if (desc) result.description = desc;
    return result;
  }
  if (schema instanceof z.ZodNumber) {
    const result: Record<string, unknown> = { type: "number" };
    for (const check of schema._def.checks) {
      if (check.kind === "int") result.type = "integer";
      if (check.kind === "min") {
        result[check.inclusive ? "minimum" : "exclusiveMinimum"] = check.value;
      }
      if (check.kind === "max") {
        result[check.inclusive ? "maximum" : "exclusiveMaximum"] = check.value;
      }
    }
    const desc = schema.description;
    if (desc) result.description = desc;
    return result;
  }
  if (schema instanceof z.ZodBoolean) {
    const result: Record<string, unknown> = { type: "boolean" };
    const desc = schema.description;
    if (desc) result.description = desc;
    return result;
  }
  if (schema instanceof z.ZodEnum) {
    const result: Record<string, unknown> = { enum: schema.options };
    const desc = schema.description;
    if (desc) result.description = desc;
    return result;
  }
  if (schema instanceof z.ZodArray) {
    const result: Record<string, unknown> = { items: zodToJsonSchema(schema.element), type: "array" };
    if (schema._def.minLength) result.minItems = schema._def.minLength.value;
    if (schema._def.maxLength) result.maxItems = schema._def.maxLength.value;
    const desc = schema.description;
    if (desc) result.description = desc;
    return result;
  }
  if (schema instanceof z.ZodObject) {
    return zodObjectToJsonSchema(schema);
  }
  if (schema instanceof z.ZodUnion) {
    return { oneOf: (schema.options as z.ZodTypeAny[]).map(zodToJsonSchema) };
  }
  return { type: "string" }; // fallback
}

main().catch((err) => {
  process.stderr.write(`Fatal error: ${err instanceof Error ? err.message : String(err)}\n`);
  process.exit(1);
});
