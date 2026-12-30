# outlook-personal-mcp

> [!IMPORTANT]
> **Sticky Notes are disabled by default starting with v0.1.2.** The three email tools exclude Sticky Notes, even when you enable the separate notes tools. For email only, leave `OUTLOOK_MCP_ENABLE_NOTES` unset or set it to `"false"`. Restart your MCP client after changing this setting.

A small, self-hosted **MCP server** that gives an LLM (Claude Code, Claude Desktop, or any
MCP client) **read-only** access to a **personal Outlook.com** mailbox (outlook.com /
hotmail.com / live.com) through the Microsoft Graph API.

The python mcp server can be installed at https://pypi.org/project/outlook-personal-mcp/

It authenticates against Microsoft's **consumer** OAuth endpoint (`/consumers`), which is
what lets *personal* Microsoft accounts sign in. Most "Microsoft 365" connectors are
registered as work/school-only apps and will reject a personal account — this one is built
specifically for personal mailboxes.

> The server caches OAuth tokens locally in `~/.outlook-personal-mcp/token.json`.
> It queries Microsoft Graph and returns selected content to your MCP client.

## Tools

| Tool | Description |
| --- | --- |
| `search_mail(query, max_results)` | Search email, excluding Sticky Notes. |
| `list_recent_mail(max_results, unread_only)` | Newest inbox messages. |
| `get_message(message_id)` | Full content of one message. |

All tools are read-only — the app requests only the `Mail.Read` scope. No send, no delete.

### Sticky Notes privacy in 0.1.2

Outlook.com syncs some Sticky Notes into the mailbox. Mail.Read reaches these items.
The three mail tools exclude Sticky Notes even when note access is enabled.
The server checks the MAPI message class and skips unknown types. Direct reads
check metadata before requesting a body and verify the class again before returning it.
This is an application filter, not a change to Microsoft permissions.

Leave `OUTLOOK_MCP_ENABLE_NOTES` unset (default false) for email only. To opt in,
set `OUTLOOK_MCP_ENABLE_NOTES=true` in the MCP server environment and restart it.
For a PowerShell session, use `$env:OUTLOOK_MCP_ENABLE_NOTES = "true"`.
Only the value true (case insensitive) enables the following tools.

| Optional tool | Result |
| --- | --- |
| `list_notes(max_results)` | Synced Sticky Note IDs and modification times |
| `search_notes(query, max_results)` | Matching note IDs and modification times |
| `get_note(note_id)` | Full note body and content type |

Enable only for trusted clients. Full reads return content to your MCP client, including
any secrets in the note. Set the variable to false and restart to disable all three tools.
Search examines up to 50 mailbox candidates per call and checks individual IDs, so
filtered searches can be slower and return fewer matches. Results depend on Graph indexing.


---

## Setup

### 1. Register your own Azure app (free — no paid subscription needed)

Each user brings their own app registration, so no shared infrastructure or credentials.

1. Go to <https://entra.microsoft.com> → **App registrations** → **New registration**.
2. **Name:** anything, e.g. `Outlook MCP`.
3. **Supported account types:** **Personal Microsoft accounts only**
   *(or "any org directory and personal Microsoft accounts" if you also use work accounts).*
4. **Redirect URI:** platform **Public client/native (mobile & desktop)**, value:
   `http://localhost:8765/callback`
5. **Register**, then copy the **Application (client) ID** from the Overview page.
6. **Authentication** → enable **Allow public client flows** → **Save**.
7. **API permissions** → **Add a permission** → **Microsoft Graph** → **Delegated** →
   add `Mail.Read` (also `offline_access` and `User.Read` if not auto-added). No admin
   consent is required for a personal account.

### 2. Install

With [uv](https://docs.astral.sh/uv/) (recommended):

```sh
# clone, then from the repo root:
uv sync
```

Or install into any environment with pip:

```sh
pip install .
```

### 3. Configure and sign in (one time)

```sh
# PowerShell
$env:OUTLOOK_MCP_CLIENT_ID = "<your-application-client-id>"
uv run outlook-personal-mcp-auth
```

```sh
# bash / zsh
export OUTLOOK_MCP_CLIENT_ID="<your-application-client-id>"
uv run outlook-personal-mcp-auth
```

A browser opens; sign in and approve. Your refresh token is cached and auto-renews after that.

### 4. Register with your MCP client

**Claude Code:**

```sh
claude mcp add --scope user outlook \
  --env OUTLOOK_MCP_CLIENT_ID=<client-id> \
  -- uv --directory /path/to/outlook-personal-mcp run outlook-personal-mcp
```

**Claude Desktop / other clients** — add to the MCP config file:

```json
{
  "mcpServers": {
    "outlook": {
      "command": "uv",
      "args": ["--directory", "/path/to/outlook-personal-mcp", "run", "outlook-personal-mcp"],
      "env": { "OUTLOOK_MCP_CLIENT_ID": "<client-id>" }
    }
  }
}
```

A one-click **Desktop Extension** bundle (`manifest.json`) is also included — see
[Desktop Extension](#desktop-extension) below.

---

## Configuration

| Env var | Required | Default | Purpose |
| --- | --- | --- | --- |
| `OUTLOOK_MCP_CLIENT_ID` | yes | — | Application (client) ID from your Azure app registration. |
| `OUTLOOK_MCP_REDIRECT_PORT` | no | `8765` | Loopback port; must match the redirect URI port you registered. |

## Desktop Extension

`manifest.json` follows the [MCP Bundle / Desktop Extension](https://github.com/anthropics/mcpb)
spec. It prompts the user for their client ID on install. To build the installable bundle:

```sh
npx @anthropic-ai/mcpb pack
```

Then open the resulting `.mcpb` file with Claude Desktop.

## Re-authenticating

If the cached token is revoked or expires beyond refresh, just run the sign-in again:

```sh
uv run outlook-personal-mcp-auth
```

## Security notes

- Read-only (`Mail.Read`) — the server cannot send, move, or delete mail.
- Tokens never leave your machine; `~/.outlook-personal-mcp/token.json` is excluded from git.
- Each user uses their own Azure app registration, so there is no shared client secret.

## License

MIT — see [LICENSE](LICENSE).
