import {
  PublicClientApplication,
  type AuthenticationResult,
  type DeviceCodeRequest,
} from "@azure/msal-node";
import { readFileSync, writeFileSync, mkdirSync, existsSync } from "node:fs";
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

function loadCachedToken(): AuthenticationResult | null {
  try {
    if (!existsSync(CACHE_FILE)) return null;
    const raw = readFileSync(CACHE_FILE, "utf-8");
    const cached = JSON.parse(raw) as AuthenticationResult & {
      expiresOn?: string;
    };
    // Check if token is still valid (with 5-minute buffer)
    const expiresOn = cached.expiresOn ? new Date(cached.expiresOn) : null;
    if (expiresOn && expiresOn.getTime() > Date.now() + 5 * 60 * 1000) {
      return cached;
    }
    return null; // Expired — will re-authenticate
  } catch {
    return null;
  }
}

function saveCachedToken(result: AuthenticationResult): void {
  try {
    if (!existsSync(CACHE_DIR)) {
      mkdirSync(CACHE_DIR, { recursive: true, mode: 0o700 });
    }
    writeFileSync(CACHE_FILE, JSON.stringify(result, null, 2), {
      encoding: "utf-8",
      mode: 0o600, // Owner read/write only — tokens are sensitive
    });
  } catch {
    // Non-fatal — just means next run will re-authenticate
  }
}

export async function authenticate(
  clientId: string,
  tenantId: string
): Promise<string> {
  // Try cached token first
  const cached = loadCachedToken();
  if (cached?.accessToken) {
    return cached.accessToken;
  }

  const pca = new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
  });

  // Try to use a cached MSAL account (silent refresh)
  const accounts = await pca.getTokenCache().getAllAccounts();
  if (accounts.length > 0) {
    try {
      const silent = await pca.acquireTokenSilent({
        account: accounts[0],
        scopes: SCOPES,
      });
      if (silent?.accessToken) {
        saveCachedToken(silent);
        return silent.accessToken;
      }
    } catch {
      // Fall through to device code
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

  saveCachedToken(result);
  return result.accessToken;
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
    cachedToken = await authenticate(clientId, tenantId);
    // MSAL tokens last 1 hour by default
    expiresAt = Date.now() + 60 * 60 * 1000;
    return cachedToken;
  };
}
