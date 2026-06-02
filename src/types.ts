import type { z } from "zod";

export type AccessTokenGetter = () => Promise<string>;

export type ToolResult = {
  content: Array<{ text: string; type: "text" }>;
  isError?: boolean;
};

export type ToolAnnotations = {
  destructiveHint?: boolean;
  idempotentHint?: boolean;
  openWorldHint?: boolean;
  readOnlyHint?: boolean;
};

export type OutlookTool<Schema extends z.ZodObject<z.ZodRawShape> = z.ZodObject<z.ZodRawShape>> = {
  name: string;
  description: string;
  schema: Schema;
  annotations?: ToolAnnotations;
  execute: (args: unknown) => Promise<ToolResult>;
};

/** Minimal createTool helper — wraps execute output in MCP content format. */
export function createTool<Schema extends z.ZodObject<z.ZodRawShape>>(config: {
  name: string;
  description: string;
  schema: Schema;
  annotations?: ToolAnnotations;
  execute: (args: z.output<Schema>) => Promise<unknown>;
}): OutlookTool<Schema> {
  return {
    annotations: config.annotations,
    description: config.description,
    name: config.name,
    schema: config.schema,
    execute: async (args: unknown) => {
      const result = await config.execute(args as z.output<Schema>);
      return {
        content: [{ text: JSON.stringify(result, null, 2), type: "text" as const }],
      };
    },
  };
}
