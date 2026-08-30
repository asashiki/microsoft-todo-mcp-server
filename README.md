# microsoft-todo-mcp-server

**Use Microsoft To Do from any MCP client—without creating your own Azure app registration.**

Create, update, complete, and organize task lists, tasks, and checklist items through the Microsoft Graph To Do API.

![An AI request creates a task in Microsoft To Do through the MCP server](.github/assets/overview.svg)

## Features

- 13 MCP tools for task lists, tasks, and checklist items
- Stdio transport for local desktop MCP clients
- Streamable HTTP transport for remote MCP clients
- Optional OAuth password gate for remote MCP clients
- Browser login for local machines
- Device-code login for headless VPS or SSH environments
- Zero Azure app registration by default; uses Microsoft's well-known Graph Command Line Tools client ID

## Quick start

Sign in once:

```bash
uvx microsoft-todo-mcp-server --login
```

Then add the local MCP server to your client:

```json
{
  "mcpServers": {
    "microsoft-todo": {
      "command": "uvx",
      "args": ["microsoft-todo-mcp-server"]
    }
  }
}
```

Using a headless VPS or a remote MCP URL? Continue with [Authentication](#authentication) and [Streamable HTTP](#streamable-http).

## Tools

### Task Lists

| Tool | Description |
|------|-------------|
| `list_task_lists` | List all task lists |
| `create_task_list` | Create a new task list |
| `update_task_list` | Rename a task list |
| `delete_task_list` | Delete a task list |

### Tasks

| Tool | Description |
|------|-------------|
| `list_tasks` | List tasks in a list with pagination, filtering, and ordering |
| `create_task` | Create a task with title, body, due date, and importance |
| `update_task` | Update task fields |
| `complete_task` | Mark a task as completed |
| `delete_task` | Delete a task |

### Checklist Items

| Tool | Description |
|------|-------------|
| `list_checklist_items` | List subtasks of a task |
| `create_checklist_item` | Add a subtask |
| `update_checklist_item` | Update or check/uncheck a subtask |
| `delete_checklist_item` | Delete a subtask |

## Authentication

The server requests these Microsoft Graph delegated permissions:

- `Tasks.ReadWrite`
- `User.Read`

The token cache is stored in the current OS user's config directory, for example:

```text
~/.config/microsoft-todo-mcp-server/
```

Important: authenticate as the same OS user that will run the MCP server. A systemd service running as `todo-mcp` will not see tokens cached under your normal SSH user.

### Local Browser Login

Use this on a desktop machine:

```bash
uvx microsoft-todo-mcp-server --login
```

Or start the stdio server directly; the first tool call will trigger browser login.

### Headless Device-Code Login

Use this on a VPS over SSH:

```bash
uvx microsoft-todo-mcp-server --auth-mode device-code --login
```

The command prints a Microsoft login URL and a code. Open the URL on your own computer, enter the code, and sign in. After that, the server can refresh tokens from the local cache.

## Transport options

### Streamable HTTP

Run a local Streamable HTTP MCP endpoint:

```bash
uvx microsoft-todo-mcp-server \
  --transport streamable-http \
  --host 127.0.0.1 \
  --port 8000 \
  --path /mcp
```

Endpoint:

```text
http://127.0.0.1:8000/mcp
```

## Configuration

CLI flags can also be set with environment variables.

| CLI flag | Environment variable | Default | Description |
|----------|----------------------|---------|-------------|
| `--transport` | `MCP_TRANSPORT` | `stdio` | `stdio`, `sse`, or `streamable-http` |
| `--host` | `MCP_HOST` | `127.0.0.1` | HTTP bind address |
| `--port` | `MCP_PORT` | `8000` | HTTP bind port |
| `--path` | `MCP_PATH` | `/mcp` | Streamable HTTP endpoint path |
| `--auth-mode` | `MS_TODO_AUTH_MODE` | `browser` | `browser` or `device-code` |
| `--allowed-host` | `MCP_ALLOWED_HOSTS` | localhost only | Allowed Host headers, comma-separated in env |
| `--allowed-origin` | `MCP_ALLOWED_ORIGINS` | localhost only | Allowed browser Origins, comma-separated in env |
| n/a | `AZURE_TENANT_ID` | `common` | Microsoft tenant ID, `common`, `organizations`, or `consumers` |
| n/a | `PUBLIC_BASE_URL` | _(empty)_ | Public origin, required when `MCP_AUTH_PASSWORD` is set |
| n/a | `MCP_OAUTH_BASE_PATH` | `/mcp/todo` | OAuth discovery and authorization path prefix |
| n/a | `MCP_AUTH_PASSWORD` | _(empty)_ | Password gate for remote connectors. Leave empty to disable auth |
| n/a | `MCP_AUTH_SERVICE_NAME` | `microsoft-todo-mcp-server` | Display name on the password authorization page |

Example:

```bash
MCP_TRANSPORT=streamable-http \
MCP_HOST=127.0.0.1 \
MCP_PORT=8000 \
MCP_PATH=/mcp \
MS_TODO_AUTH_MODE=device-code \
uvx microsoft-todo-mcp-server
```

## OAuth Password Auth

Set `MCP_AUTH_PASSWORD` to enable the same minimal OAuth Authorization Code password gate used by the other Asashiki MCP tools.

When enabled:

- unauthenticated MCP requests return `401`
- the response includes `WWW-Authenticate: Bearer resource_metadata="..."`
- clients can dynamically register with `/oauth/register`
- the authorization page asks for the configured password
- successful authorization returns a short-lived code and then a Bearer token

For path-based deployments such as `https://api.asashiki.com/mcp/todo`, set:

```bash
PUBLIC_BASE_URL=https://api.asashiki.com
MCP_OAUTH_BASE_PATH=/mcp/todo
MCP_AUTH_PASSWORD=replace-with-a-long-random-password
MCP_AUTH_SERVICE_NAME=microsoft-todo-mcp
```

The OAuth endpoints are mounted under the MCP path:

```text
https://api.asashiki.com/mcp/todo/.well-known/oauth-protected-resource
https://api.asashiki.com/mcp/todo/.well-known/oauth-authorization-server
https://api.asashiki.com/mcp/todo/oauth/register
https://api.asashiki.com/mcp/todo/oauth/authorize
https://api.asashiki.com/mcp/todo/oauth/token
```

## Deployment

Do not expose this server directly to the public internet without authentication. It uses cached Microsoft Graph credentials and can read or modify your Microsoft To Do data.

Recommended patterns:

- Bind the MCP server to `127.0.0.1` and publish it through Cloudflare Tunnel, Tailscale, or another private tunnel.
- If you bind to `0.0.0.0`, put it behind HTTPS, authentication, and ideally an IP allowlist.
- Set `--allowed-host` to the external hostname used by your MCP client.

### VPS With systemd

This example installs the server from GitHub and runs it on `127.0.0.1:8000`.

```bash
sudo useradd --system --create-home --shell /bin/bash todo-mcp
sudo -iu todo-mcp bash
curl -LsSf https://astral.sh/uv/install.sh | sh
export PATH="$HOME/.local/bin:$PATH"
git clone https://github.com/asashiki/microsoft-todo-mcp-server.git
cd microsoft-todo-mcp-server
uv sync
uv run microsoft-todo-mcp-server --auth-mode device-code --login
exit
```

Create `/etc/systemd/system/microsoft-todo-mcp.service`:

```ini
[Unit]
Description=Microsoft To Do MCP Server
After=network-online.target
Wants=network-online.target

[Service]
User=todo-mcp
WorkingDirectory=/home/todo-mcp/microsoft-todo-mcp-server
Environment=MCP_TRANSPORT=streamable-http
Environment=MCP_HOST=127.0.0.1
Environment=MCP_PORT=8000
Environment=MCP_PATH=/mcp
Environment=MS_TODO_AUTH_MODE=device-code
Environment=PUBLIC_BASE_URL=https://api.asashiki.com
Environment=MCP_OAUTH_BASE_PATH=/mcp/todo
Environment=MCP_AUTH_PASSWORD=replace-with-a-long-random-password
Environment=MCP_AUTH_SERVICE_NAME=microsoft-todo-mcp
Environment=PATH=/home/todo-mcp/.local/bin:/usr/local/sbin:/usr/local/bin:/usr/sbin:/usr/bin
ExecStart=/home/todo-mcp/.local/bin/uv run microsoft-todo-mcp-server
Restart=on-failure
RestartSec=5

[Install]
WantedBy=multi-user.target
```

Start it:

```bash
sudo systemctl daemon-reload
sudo systemctl enable --now microsoft-todo-mcp
sudo systemctl status microsoft-todo-mcp
```

Local endpoint on the VPS:

```text
http://127.0.0.1:8000/mcp
```

If `uv` is not at `/home/todo-mcp/.local/bin/uv`, run this and update `ExecStart`:

```bash
sudo -iu todo-mcp which uv
```

### Cloudflare Tunnel

Cloudflare Tunnel is the easiest way to expose the server without opening a public VPS port.

Run the MCP server bound to localhost, either manually or with the systemd service above:

```bash
uv run microsoft-todo-mcp-server \
  --transport streamable-http \
  --host 127.0.0.1 \
  --port 8000 \
  --path /mcp \
  --allowed-host todo-mcp.example.com
```

Create a tunnel:

```bash
sudo cloudflared tunnel login
sudo cloudflared tunnel create microsoft-todo-mcp
sudo cloudflared tunnel route dns microsoft-todo-mcp todo-mcp.example.com
```

Create `/etc/cloudflared/config.yml`:

```yaml
tunnel: microsoft-todo-mcp
credentials-file: /root/.cloudflared/<tunnel-id>.json

ingress:
  - hostname: todo-mcp.example.com
    service: http://127.0.0.1:8000
  - service: http_status:404
```

Install and start the tunnel:

```bash
sudo cloudflared service install
sudo systemctl enable --now cloudflared
sudo systemctl status cloudflared
```

Remote MCP endpoint:

```text
https://todo-mcp.example.com/mcp
```

If you enable Cloudflare Access, configure your MCP client to send either a user session or service-token headers:

```text
CF-Access-Client-Id: <client-id>
CF-Access-Client-Secret: <client-secret>
```

The exact header configuration depends on your MCP client.

### VPS Reverse Proxy

If you use Nginx or Caddy instead of Cloudflare Tunnel, keep the MCP server on localhost and proxy HTTPS traffic to it.

Example Nginx server:

```nginx
server {
    listen 443 ssl http2;
    server_name todo-mcp.example.com;

    ssl_certificate /etc/letsencrypt/live/todo-mcp.example.com/fullchain.pem;
    ssl_certificate_key /etc/letsencrypt/live/todo-mcp.example.com/privkey.pem;

    location /mcp {
        proxy_pass http://127.0.0.1:8000/mcp;
        proxy_http_version 1.1;
        proxy_set_header Host $host;
        proxy_set_header X-Forwarded-Proto https;
        proxy_set_header X-Forwarded-For $proxy_add_x_forwarded_for;
        proxy_buffering off;

        # Add auth here: basic auth, mTLS, IP allowlist, VPN, or external auth.
        # Do not leave this endpoint public.
    }
}
```

Start the MCP server with the external host allowed:

```bash
uv run microsoft-todo-mcp-server \
  --transport streamable-http \
  --host 127.0.0.1 \
  --port 8000 \
  --path /mcp \
  --allowed-host todo-mcp.example.com
```

## Development

```bash
git clone https://github.com/asashiki/microsoft-todo-mcp-server.git
cd microsoft-todo-mcp-server
uv sync

# Run stdio
uv run microsoft-todo-mcp-server

# Run Streamable HTTP
uv run microsoft-todo-mcp-server --transport streamable-http --host 127.0.0.1 --port 8000

# Lint
uv run ruff check src/
```

## License

Apache-2.0
