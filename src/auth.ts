import {
  PublicClientApplication,
  type AuthenticationResult,
  type DeviceCodeRequest,
  type ICachePlugin,
  type TokenCacheContext,
} from "@azure/msal-node";
import { chmodSync, existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import { homedir } from "node:os";
import { join } from "node:path";

// Microsoft Graph scopes required for email + calendar access
const SCOPES = [
  "https://graph.microsoft.com/Mail.ReadWrite",
  "https://graph.microsoft.com/Mail.Send",
  "https://graph.microsoft.com/Calendars.ReadWrite",
  "https://graph.microsoft.com/User.Read",
  "offline_access",
];

const CACHE_DIR = join(homedir(), ".outlook-mcp");
const CACHE_FILE = join(CACHE_DIR, "token-cache.json");

function ensureCacheDir(): void {
  if (!existsSync(CACHE_DIR)) {
    mkdirSync(CACHE_DIR, { recursive: true, mode: 0o700 });
  }
  chmodSync(CACHE_DIR, 0o700);
}

function createFileCachePlugin(): ICachePlugin {
  return {
    async beforeCacheAccess(cacheContext: TokenCacheContext) {
      try {
        if (!existsSync(CACHE_FILE)) return;
        const cache = readFileSync(CACHE_FILE, "utf-8");
        if (cache.trim()) cacheContext.tokenCache.deserialize(cache);
      } catch {
        // Ignore unreadable or legacy cache files; MSAL will request a fresh login.
      }
    },
    async afterCacheAccess(cacheContext: TokenCacheContext) {
      if (!cacheContext.cacheHasChanged) return;
      ensureCacheDir();
      writeFileSync(CACHE_FILE, cacheContext.tokenCache.serialize(), {
        encoding: "utf-8",
        mode: 0o600,
      });
      chmodSync(CACHE_FILE, 0o600);
    },
  };
}

export async function authenticate(
  clientId: string,
  tenantId: string
): Promise<AuthenticationResult> {
  const pca = new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
    cache: {
      cachePlugin: createFileCachePlugin(),
    },
  });

  // Try to use a cached MSAL account. The cache plugin persists refresh tokens.
  const accounts = await pca.getTokenCache().getAllAccounts();
  for (const account of accounts) {
    try {
      const silent = await pca.acquireTokenSilent({
        account,
        scopes: SCOPES,
      });
      if (silent?.accessToken) {
        return silent;
      }
    } catch {
      // Try the next cached account, then fall through to device code.
    }
  }

  // Device code flow — user visits a URL and enters a short code
  const deviceCodeRequest: DeviceCodeRequest = {
    scopes: SCOPES,
    deviceCodeCallback: (response) => {
      // Print to stderr so it shows in terminal even when stdout is used for MCP
      process.stderr.write("\n" + "=".repeat(60) + "\n");
      process.stderr.write("MICROSOFT LOGIN REQUIRED\n");
      process.stderr.write("=".repeat(60) + "\n");
      process.stderr.write(response.message + "\n");
      process.stderr.write("=".repeat(60) + "\n\n");
    },
  };

  const result = await pca.acquireTokenByDeviceCode(deviceCodeRequest);
  if (!result?.accessToken) {
    throw new Error("Authentication failed: no access token returned.");
  }

  return result;
}

export function createTokenGetter(
  clientId: string,
  tenantId: string
): () => Promise<string> {
  let cachedToken: string | null = null;
  let expiresAt = 0;

  return async () => {
    // Refresh 5 minutes before expiry
    if (cachedToken && Date.now() < expiresAt - 5 * 60 * 1000) {
      return cachedToken;
    }
    const result = await authenticate(clientId, tenantId);
    cachedToken = result.accessToken;
    expiresAt = result.expiresOn?.getTime() ?? Date.now() + 60 * 60 * 1000;
    return cachedToken;
  };
}
