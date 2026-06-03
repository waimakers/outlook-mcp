# Outlook MCP

A local MCP (Model Context Protocol) server that gives Claude and other AI assistants access to your Microsoft Outlook — email, calendar, drafts — running entirely on your own machine.

The MCP server runs locally and calls Microsoft Graph directly from your machine. Email and calendar data is returned to the MCP client you configure (for example Claude Desktop), so review that client's data handling before using it with sensitive mailboxes.

Authentication is handled via Microsoft's device-code flow. OAuth tokens are kept in process memory by this server and are not persisted to disk.

---

## Tools

| Tool | Description |
|------|-------------|
| `get_emails` | Fetch emails from inbox/sent/drafts by date range |
| `search_emails` | Search by sender, recipient, subject, or keywords |
| `get_email` | Get full content of one or more emails by ID |
| `create_draft_email` | Create a new draft email |
| `create_reply_draft` | Create a reply draft to an existing email |
| `update_draft` | Update recipients, subject, or body of a draft |
| `send_email` | Send an email immediately |
| `get_events` | Fetch calendar events by date range |
| `create_event` | Create a calendar event (supports Teams meetings) |
| `update_event` | Update an existing calendar event |
| `delete_event` | Delete a calendar event |

---

## Setup

**Prerequisite:** Node.js 20 or newer.

### Step 1 — Register a free Azure app (5 minutes)

You need a Microsoft Azure app registration to access the Graph API. This is free and takes about 5 minutes.

1. Go to [portal.azure.com](https://portal.azure.com) and sign in with your Microsoft account
2. Search for **"App registrations"** and click **New registration**
3. Fill in:
   - **Name**: `Outlook MCP` (or any name you like)
   - **Supported account types**: Choose based on your needs:
     - *Personal Microsoft accounts only* — for Outlook.com / Hotmail
     - *Accounts in any organizational directory and personal Microsoft accounts* — for Microsoft 365 work accounts
4. **Redirect URI**: Leave blank (device code flow doesn't need one)
5. Click **Register**
6. Copy the **Application (client) ID** — you'll need this in Step 3

**Enable public-client device-code auth:**

7. In your new app, click **Authentication**
8. Under **Advanced settings**, set **Allow public client flows** to **Yes**
9. Click **Save**

**Add API permissions:**

10. In your new app, click **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated permissions**
11. Add these permissions:
   - `Mail.ReadWrite`
   - `Mail.Send`
   - `Calendars.ReadWrite`
   - `User.Read`
   - `offline_access`
12. Click **Add permissions**

> **Note:** You do NOT need to grant admin consent. These are delegated (user) permissions that you approve yourself during first login.
> You also do NOT need a client secret for this local MCP server.

---

### Step 2 — Install and configure

```bash
git clone https://github.com/waimakers/outlook-mcp.git
cd outlook-mcp
npm install
```

`npm install` builds the `dist/` files used by MCP clients. You can also rebuild manually with `npm run build`.

Copy the example config:

```bash
cp .env.example .env
```

Edit `.env` and paste your Client ID:

```env
AZURE_CLIENT_ID=xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx
AZURE_TENANT_ID=common
```

> **AZURE_TENANT_ID**: Leave as `common` to support any Microsoft account. Set to your tenant domain (e.g., `contoso.onmicrosoft.com`) to restrict to your organisation.

---

### Step 3 — Build

```bash
npm run build
```

---

### Step 4 — Configure Claude Desktop

Add the server to your Claude Desktop config file:

**macOS**: `~/Library/Application Support/Claude/claude_desktop_config.json`
**Windows**: `%APPDATA%\Claude\claude_desktop_config.json`

```json
{
  "mcpServers": {
    "outlook": {
      "command": "node",
      "args": ["/absolute/path/to/outlook-mcp/dist/index.js"]
    }
  }
}
```

Replace `/absolute/path/to/outlook-mcp` with the actual path where you cloned the repo.

**Windows example:**
```json
{
  "mcpServers": {
    "outlook": {
      "command": "node",
      "args": ["C:\\Users\\YourName\\outlook-mcp\\dist\\index.js"]
    }
  }
}
```

If you install the package globally or through a client that supports package commands, you can use `outlook-mcp` as the command.

---

### Step 5 — First run (login)

Restart Claude Desktop. The first time an Outlook tool is called, the server prints a Microsoft device-code login prompt to stderr. Depending on your MCP client, this may appear in the client logs rather than in a visible terminal:

```
============================================================
MICROSOFT LOGIN REQUIRED
============================================================
To sign in, use a web browser to open https://microsoft.com/devicelogin
and enter the code: ABCD1234
============================================================
```

1. Open your browser and go to [microsoft.com/devicelogin](https://microsoft.com/devicelogin)
2. Enter the code shown in the terminal
3. Sign in with your Microsoft account
4. Done — the server can now call Microsoft Graph while it is running

You may need to log in again after restarting Claude Desktop or the MCP server.

---

## Development

```bash
# Run directly with hot reload (no build step)
npm run dev

# Build
npm run build

# Build, schema smoke test, mocked Graph test, and auth diagnostics test
npm test

# Run built version
npm start
```

---

## Security notes

- OAuth tokens are not persisted to disk by this server
- The `.gitignore` excludes `.env` and token-cache files — these are never committed
- Email data is never stored by this server — it's fetched live and returned to the configured MCP client
- Microsoft Graph API calls go directly from your machine to `graph.microsoft.com` — no intermediary servers from this project
- Your MCP client may send returned tool data to its configured AI provider; review that client separately

---

## Troubleshooting

**`AZURE_CLIENT_ID is not set`**
→ Make sure `.env` exists and contains your client ID (not `.env.example`)

**`Azure device-code endpoint rejected the app (unauthorized_client, HTTP 400; AADSTS7000112)`**
→ The Azure app registration is disabled. Re-enable the app registration or use a new enabled app's Application (client) ID.

**`Azure device-code endpoint rejected the app (unauthorized_client, HTTP 400; AADSTS700016)`**
→ The client ID is not valid for the selected tenant. Check `AZURE_CLIENT_ID` and leave `AZURE_TENANT_ID=common` unless you intentionally restrict sign-in to one tenant.

**Microsoft login prompt does not show a code**
→ Check that the app registration is enabled and **Allow public client flows** is set to **Yes** under the app's Authentication settings.

**`AADSTS70011: The provided request must include a 'scope' input parameter`**
→ Check that you added the delegated permissions in Step 1

**`AADSTS65001: The user has not consented`**
→ Complete the device-code login again — you'll be prompted to grant permission

**Token expired / need to re-authenticate**
→ Restart Claude Desktop or the MCP server — you'll be prompted to log in again

Microsoft reference: device-code auth is a public-client flow, and public-client flows must be enabled for app registrations that use it:
[MSAL client applications](https://learn.microsoft.com/en-us/entra/identity-platform/msal-client-applications).

---

## License

MIT
