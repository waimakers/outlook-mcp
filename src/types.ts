import type { z } from "zod";

export type AccessTokenGetter = () => Promise<string>;

export type ToolAnnotations = {
  destructiveHint?: boolean;
  idempotentHint?: boolean;
  openWorldHint?: boolean;
  readOnlyHint?: boolean;
};

/** Minimal createTool helper — wraps execute output in MCP content format. */
export function createTool<Schema extends z.ZodType>(config: {
  name: string;
  description: string;
  schema: Schema;
  annotations?: ToolAnnotations;
  execute: (args: z.output<Schema>) => Promise<unknown>;
}) {
  return {
    ...config,
    execute: async (args: z.output<Schema>) => {
      const result = await config.execute(args);
      return {
        content: [{ text: JSON.stringify(result, null, 2), type: "text" as const }],
      };
    },
  };
}
