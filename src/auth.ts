import {
  type AccountInfo,
  PublicClientApplication,
  type AuthenticationResult,
  type DeviceCodeRequest,
} from "@azure/msal-node";

// Microsoft Graph scopes required for email + calendar access
const SCOPES = [
  "https://graph.microsoft.com/Mail.ReadWrite",
  "https://graph.microsoft.com/Mail.Send",
  "https://graph.microsoft.com/Calendars.ReadWrite",
  "https://graph.microsoft.com/User.Read",
  "offline_access",
];

function createPublicClientApplication(clientId: string, tenantId: string) {
  return new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
  });
}

async function acquireToken(pca: PublicClientApplication): Promise<AuthenticationResult> {
  // Try to use the in-memory MSAL cache first. Tokens are not persisted to disk.
  const accounts = await pca.getTokenCache().getAllAccounts();
  if (accounts.length > 1) {
    throw new Error(
      `Multiple Microsoft accounts are cached in this server process (${accounts.map(formatAccount).join(", ")}). ` +
      "Restart the MCP server and authenticate with only the mailbox you want to use."
    );
  }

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

function formatAccount(account: AccountInfo): string {
  return account.username || account.name || account.homeAccountId || "unknown account";
}

export async function authenticate(
  clientId: string,
  tenantId: string
): Promise<AuthenticationResult> {
  return acquireToken(createPublicClientApplication(clientId, tenantId));
}

export function createTokenGetter(
  clientId: string,
  tenantId: string
): () => Promise<string> {
  const pca = createPublicClientApplication(clientId, tenantId);
  let cachedToken: string | null = null;
  let expiresAt = 0;

  return async () => {
    // Refresh 5 minutes before expiry
    if (cachedToken && Date.now() < expiresAt - 5 * 60 * 1000) {
      return cachedToken;
    }
    const result = await acquireToken(pca);
    cachedToken = result.accessToken;
    expiresAt = result.expiresOn?.getTime() ?? Date.now() + 60 * 60 * 1000;
    return cachedToken;
  };
}
