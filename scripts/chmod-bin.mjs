import { chmod } from "node:fs/promises";

try {
  await chmod(new URL("../dist/index.js", import.meta.url), 0o755);
} catch {
  // Best effort only. MCP clients can still run the server with: node dist/index.js
}
