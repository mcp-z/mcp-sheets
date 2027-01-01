# @mcp-z/mcp-sheets

MCP server for Google Sheets integration with OAuth authentication, spreadsheet management, batch operations, and advanced formatting

Requires Node.js >=20. The examples use `npx`, included with npm, to run this server and `@mcp-z/cli`.

## Common uses

- Find spreadsheets and sheets
- Inspect workbook structure and metadata in selected cells
- Append and update data
- Apply formatting, validation, and charts

## Transports

MCP supports stdio and HTTP.

Both the 2025 and 2026-07-28 protocol revisions are served, over either transport, from the same
server. Your client negotiates whichever it speaks. A 2025 client keeps working with no change,
and support for it is not being dropped. The 2026-07-28 revision is stateless, so a client speaking
it sends no `initialize` handshake and carries no session id.

**Stdio**
```json
{
  "mcpServers": {
    "sheets": {
      "command": "npx",
      "args": ["-y", "@mcp-z/mcp-sheets"]
    }
  }
}
```

**HTTP**
```json
{
  "mcpServers": {
    "sheets": {
      "type": "http",
      "url": "http://localhost:9004/mcp",
      "start": {
        "command": "npx",
        "args": ["-y", "@mcp-z/mcp-sheets", "--port=9004"]
      }
    }
  }
}
```

`start` is an extension used by `npx @mcp-z/cli up` to launch HTTP servers for you. The HTTP endpoint is `/mcp`.

## Create a Google Cloud app

1. Go to [Google Cloud Console](https://console.cloud.google.com/).
2. Create or select a project.
3. Enable the Google Sheets API and Google Drive API.
4. Create OAuth 2.0 credentials (Desktop app).
5. Copy the Client ID and Client Secret.
6. Select the credential type that matches your transport:
   - For stdio, choose "Desktop app" under APIs & Services.
   - For HTTP, choose "Web application" and add your public `/oauth/callback` URL. Local HTTP uses the port configured with `--port` or `PORT`.
   - For local hosting, add `http://127.0.0.1` for the [ephemeral redirect URL](https://en.wikipedia.org/wiki/Ephemeral_port).
7. Enable OAuth2 [scopes](https://console.cloud.google.com/auth/scopes): openid https://www.googleapis.com/auth/userinfo.profile https://www.googleapis.com/auth/userinfo.email https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive
8. Add [test emails](https://console.cloud.google.com/auth/audience)

## OAuth modes

Configure via environment variables or the `env` block in `.mcp.json`. See `server.json` for the full list of options.

### Configuration file

Keep the client secret out of your shell and out of `.mcp.json` by putting it in a private file the server reads at startup, `~/.config/mcp-z/mcp-sheets/.env`:

```bash
mkdir -p ~/.config/mcp-z/mcp-sheets && chmod 700 ~/.config/mcp-z/mcp-sheets
printf 'GOOGLE_CLIENT_ID=your-client-id\nGOOGLE_CLIENT_SECRET=your-client-secret\n' > ~/.config/mcp-z/mcp-sheets/.env
chmod 600 ~/.config/mcp-z/mcp-sheets/.env
```

The server uses the first of `.mcp-z/mcp-sheets/.env` beside the nearest `.mcp.json` (else `~/.mcp-z/mcp-sheets/.env`) and `~/.config/mcp-z/mcp-sheets/.env` that exists. Anything set in the environment or in the `.mcp.json` `env` block overrides the file. On macOS and Linux the server refuses a file that other users can read.

### Loopback OAuth (default)

Environment variables:

```bash
GOOGLE_CLIENT_ID=your-client-id
GOOGLE_CLIENT_SECRET=your-client-secret
```

Example (stdio) - Create .mcp.json:
```json
{
  "mcpServers": {
    "sheets": {
      "command": "npx",
      "args": ["-y", "@mcp-z/mcp-sheets"],
      "env": {
        "GOOGLE_CLIENT_ID": "your-client-id"
      }
    }
  }
}
```

Example (http) - Create .mcp.json:
```json
{
  "mcpServers": {
    "sheets": {
      "type": "http",
      "url": "http://localhost:3000/mcp",
      "start": {
        "command": "npx",
        "args": ["-y", "@mcp-z/mcp-sheets", "--port=3000"],
        "env": {
          "GOOGLE_CLIENT_ID": "your-client-id"
        }
      }
    }
  }
}
```

Local (default): omit REDIRECT_URI → ephemeral loopback, no sign-in is asked for on localhost. Cloud: use `--auth=authorization-server` (see [Authorization Server](#authorization-server)). Over HTTP without `--auth=authorization-server`, the server refuses to start when `--base-url` or `REDIRECT_URI` names a host that is not loopback (localhost, 127.0.0.0/8, ::1).

A server without sign-in gives every caller that can reach it the saved Google account. A proxy or tunnel in front of such a server makes its callers the saved account too, so put `--auth=authorization-server` on any server a proxy or tunnel can reach.

Note: the `start` block is a helper in `npx @mcp-z/cli up` for starting an HTTP server from your `.mcp.json`. See [@mcp-z/cli](https://github.com/mcp-z/cli) for details.

### Service account

Environment variables:

```bash
AUTH_MODE=service-account
GOOGLE_SERVICE_ACCOUNT_KEY_FILE=/path/to/service-account.json
```

Example:
```json
{
  "mcpServers": {
    "sheets": {
      "command": "npx",
      "args": ["-y", "@mcp-z/mcp-sheets", "--auth=service-account"],
      "env": {
        "GOOGLE_SERVICE_ACCOUNT_KEY_FILE": "/path/to/service-account.json"
      }
    }
  }
}
```

### Authorization Server

HTTP only. Delegates sign-in to a separate authorization server (any service that publishes RFC 8414 metadata; see [`@mcp-z/oauth`'s tested Better Auth example](https://github.com/mcp-z/oauth#example-service-better-auth)). No `GOOGLE_CLIENT_ID` or `GOOGLE_CLIENT_SECRET` is needed on the MCP server in this mode.

```bash
AUTHORIZATION_SERVER_CLIENT_SECRET=your-client-secret \
  npx -y @mcp-z/mcp-sheets \
  --port=3456 \
  --base-url=https://mcp.example.com \
  --auth=authorization-server \
  --authorization-server-url=https://auth.example.com/api/auth \
  --authorization-server-client-id=mcp-sheets \
  --token-exchange-url=https://auth.example.com/exchange
```

The server listens on `127.0.0.1` only. For a public address, run a reverse proxy or tunnel on the same machine (or in the same container) that serves HTTPS at the `--base-url` address and forwards every path to `http://127.0.0.1:<port>`.

In `--auth=authorization-server` mode, every request to `/mcp` needs a bearer token issued for this server by the configured authorization server; a request without a valid one gets `401` with a `WWW-Authenticate` challenge pointing clients to `/.well-known/oauth-protected-resource/mcp`. Clients discover the authorization server from that metadata and sign in with CIMD or DCR. Keep `AUTHORIZATION_SERVER_CLIENT_SECRET` in the environment or your private `.env` file (it is refused as a CLI argument).

## How to use

```bash
# List tools
npx -y @mcp-z/cli inspect --servers sheets --tools

# Find a spreadsheet
npx -y @mcp-z/cli call-tool sheets spreadsheet-find '{"spreadsheetRef":"Quarterly Report"}'

# Copy A1:C10 to E1 on another tab of the same spreadsheet (values only)
npx -y @mcp-z/cli call-tool sheets cells-copy '{"id":"SPREADSHEET_ID","sourceGid":0,"sourceRange":"A1:C10","destinationGid":123456,"destinationRange":"E1","pasteType":"PASTE_VALUES"}'
```

## Tools

1. cells-copy
2. cells-format
3. cells-metadata-get
4. chart-create
5. columns-get
6. columns-update
7. csv-get-columns
8. dimensions-batch-update
9. dimensions-move
10. rows-append
11. rows-csv-append
12. rows-get
13. sheet-copy
14. sheet-copy-to
15. sheet-create
16. sheet-delete
17. sheet-find
18. sheet-rename
19. spreadsheet-copy
20. spreadsheet-create
21. spreadsheet-find
22. spreadsheet-metadata-get
23. spreadsheet-rename
24. validation-set
25. values-batch-update
26. values-clear
27. values-csv-update
28. values-markdown-update
29. values-replace
30. values-search

See [metadata usage](https://github.com/mcp-z/mcp-sheets/blob/master/usage/metadata.md) for workbook inspection and bounded cell reads.

### What the CSV tools accept

`csv-get-columns`, `rows-csv-append` and `values-csv-update` read a CSV from `sourceUri`:

| Server runs over | `file://` path | `http(s)://` link |
| --- | --- | --- |
| stdio | opens (percent-encoded characters such as `%20` are decoded) | any host |
| HTTP | refused | public addresses only (at most 5 redirects) |

Over HTTP a caller is not the machine's owner, so the server never reads its own files or reaches its private network: `file://` is refused without touching the disk, and a link that names, resolves to, or redirects to a private, loopback, link-local or metadata address is refused. To import a local CSV, run the server over stdio or give an http(s) link to a public address.

## Resources

1. spreadsheet

## Prompts

1. a1-notation

## Configuration reference

See [`server.json`](https://github.com/mcp-z/mcp-sheets/blob/master/server.json) for all supported environment variables, CLI arguments, and defaults.

## Storage backends

OAuth tokens (`TOKEN_STORE_URI`) are stored through [keyv-registry](https://www.npmjs.com/package/keyv-registry), which picks an adapter from the URI protocol.

The default is a JSON file under `~/.mcp-z/` (`file+shared://`), written under a lock so several mcp-z servers and the cli can share `.mcp-z/tokens.json` without undoing each other's sign-ins; upgrade them together, because an older one still rewrites the whole file. `file://` (keyv-file) and `memory://` also work with no extra setup.

Any other backend needs its adapter installed alongside this server. Adapters are resolved with `require()`, so a globally installed server finds a globally installed adapter:

```bash
npm install -g @mcp-z/mcp-sheets @keyv/redis

TOKEN_STORE_URI=redis://localhost:6379 mcp-sheets
```

A protocol whose adapter is missing fails at startup naming the package to install. This release uses keyv 6, so adapters you install should be keyv 6 releases (`@keyv/redis` 6). Sign-ins saved by earlier versions are moved to the new format on first start.

## Documentation

[API Docs](https://mcp-z.github.io/mcp-sheets)
