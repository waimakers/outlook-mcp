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

type FetchLike = (input: string | URL, init?: RequestInit) => Promise<Response>;

function createPublicClientApplication(clientId: string, tenantId: string) {
  return new PublicClientApplication({
    auth: {
      clientId,
      authority: `https://login.microsoftonline.com/${tenantId}`,
    },
  });
}

async function acquireToken(
  pca: PublicClientApplication,
  clientId: string,
  tenantId: string
): Promise<AuthenticationResult> {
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
  let sawUsableDeviceCodeResponse = false;
  const deviceCodeRequest: DeviceCodeRequest = {
    scopes: SCOPES,
    deviceCodeCallback: (response) => {
      const prompt = formatDeviceCodeLoginPrompt(response);
      if (!prompt) {
        process.stderr.write("\nMICROSOFT LOGIN NOT STARTED\n");
        process.stderr.write("Microsoft did not return a usable device-code login prompt.\n\n");
        return;
      }

      sawUsableDeviceCodeResponse = true;
      // Print to stderr so it shows in terminal even when stdout is used for MCP
      process.stderr.write("\n" + "=".repeat(60) + "\n");
      process.stderr.write("MICROSOFT LOGIN REQUIRED\n");
      process.stderr.write("=".repeat(60) + "\n");
      process.stderr.write(prompt + "\n");
      process.stderr.write("=".repeat(60) + "\n\n");
    },
  };

  let result: AuthenticationResult | null;
  try {
    result = await pca.acquireTokenByDeviceCode(deviceCodeRequest);
  } catch (error) {
    if (shouldDiagnoseDeviceCodeEndpoint(error, sawUsableDeviceCodeResponse)) {
      const diagnostic = await getDeviceCodeEndpointDiagnostic(clientId, tenantId);
      if (diagnostic) {
        throw new Error(diagnostic);
      }
    }
    throw error;
  }
  if (!result?.accessToken) {
    throw new Error("Authentication failed: no access token returned.");
  }

  return result;
}

export function formatDeviceCodeLoginPrompt(response: {
  message?: string;
  userCode?: string;
  verificationUri?: string;
}): string | null {
  const message = response.message?.trim();
  if (message) return message;

  const verificationUri = response.verificationUri?.trim();
  const userCode = response.userCode?.trim();
  if (verificationUri && userCode) {
    return `To sign in, use a web browser to open ${verificationUri}\nand enter the code: ${userCode}`;
  }

  return null;
}

function shouldDiagnoseDeviceCodeEndpoint(error: unknown, sawUsableDeviceCodeResponse: boolean): boolean {
  if (sawUsableDeviceCodeResponse) return false;
  if (!isRecord(error)) return true;
  const errorCode = typeof error.errorCode === "string" ? error.errorCode : "";
  const errorMessage = typeof error.errorMessage === "string" ? error.errorMessage : "";
  const message = typeof error.message === "string" ? error.message : "";
  return (
    errorCode === "post_request_failed" ||
    errorMessage.includes("invalid_grant") ||
    message.includes("invalid_grant")
  );
}

export async function getDeviceCodeEndpointDiagnostic(
  clientId: string,
  tenantId: string,
  fetchImpl: FetchLike = fetch
): Promise<string | null> {
  try {
    const response = await fetchImpl(
      `https://login.microsoftonline.com/${encodeURIComponent(tenantId)}/oauth2/v2.0/devicecode`,
      {
        body: new URLSearchParams({
          client_id: clientId,
          scope: SCOPES.join(" "),
        }),
        headers: { "Content-Type": "application/x-www-form-urlencoded" },
        method: "POST",
      }
    );

    if (response.ok) return null;

    let body: unknown;
    try {
      body = await response.json();
    } catch {
      body = {};
    }

    return formatDeviceCodeEndpointError(response.status, body);
  } catch (error) {
    const message = error instanceof Error ? error.message : String(error);
    return `Azure device-code authentication failed before login, and the app configuration check could not complete: ${message}`;
  }
}

export function formatDeviceCodeEndpointError(status: number, body: unknown): string {
  const error = readString(body, "error") ?? `HTTP ${status}`;
  const description = summarizeAzureErrorDescription(readString(body, "error_description"));
  const errorCodes = readNumberArray(body, "error_codes");
  const codeText = errorCodes.length > 0 ? `; AADSTS${errorCodes.join(", AADSTS")}` : "";
  const descriptionText = description ? ` ${description}` : "";

  return (
    `Azure device-code endpoint rejected the app (${error}, HTTP ${status}${codeText}).` +
    descriptionText +
    " Verify AZURE_CLIENT_ID is an enabled Azure app registration, public client/device-code auth is enabled, " +
    "AZURE_TENANT_ID is correct, and the delegated Microsoft Graph permissions are configured."
  );
}

function summarizeAzureErrorDescription(description: string | undefined): string {
  if (!description) return "";
  const normalized = description
    .replace(/[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}/gi, "<guid>")
    .replace(/\s+/g, " ")
    .trim();
  const aadstsMatch = normalized.match(/AADSTS\d+:[^.]+\.?/);
  return aadstsMatch?.[0] ?? normalized.slice(0, 300);
}

function readString(value: unknown, key: string): string | undefined {
  if (!isRecord(value)) return undefined;
  const field = value[key];
  return typeof field === "string" ? field : undefined;
}

function readNumberArray(value: unknown, key: string): number[] {
  if (!isRecord(value)) return [];
  const field = value[key];
  return Array.isArray(field) ? field.filter((item): item is number => typeof item === "number") : [];
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === "object" && value !== null;
}

function formatAccount(account: AccountInfo): string {
  return account.username || account.name || account.homeAccountId || "unknown account";
}

export async function authenticate(
  clientId: string,
  tenantId: string
): Promise<AuthenticationResult> {
  return acquireToken(createPublicClientApplication(clientId, tenantId), clientId, tenantId);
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
    const result = await acquireToken(pca, clientId, tenantId);
    cachedToken = result.accessToken;
    expiresAt = result.expiresOn?.getTime() ?? Date.now() + 60 * 60 * 1000;
    return cachedToken;
  };
}
