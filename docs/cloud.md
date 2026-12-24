# Claude Code cloud sessions

[Tiếng Việt](cloud.vi.md)

A cloud session runs in a new container each time, so an npm install or a sign-in made in one session is gone in the next. Save the setup in the cloud environment instead. Each person uses a personal environment with their own token.

## 1. Setup script

```bash
npm install -g -s graph-excel-mcp || echo "graph-excel-mcp: install failed"
mkdir -p ~/.claude   # setup skips Claude Code when this folder is missing
graph-excel-mcp setup || echo "graph-excel-mcp: skill setup failed"
```

`setup` installs the skill, which tells the agent to use `graph-excel-mcp call …` when the MCP tools are not there.

## 2. Network

With limited network access, allow these hosts:

- `graph.microsoft.com`
- `login.microsoftonline.com`

A host you allow while a session is running may still fail there with `fetch failed (ENOTFOUND)`. Start a new session, or put `NODE_USE_ENV_PROXY=1` before the command (Node 22.21 or later).

## 3. Sign-in

Sign in once on your own computer:

```bash
npx -y graph-excel-mcp login
```

Copy the refresh token to the clipboard without showing it (macOS; on Windows use `clip` instead of `pbcopy`):

```bash
node -p "JSON.parse(require('fs').readFileSync(require('os').homedir() + '/.graph-excel/token.json', 'utf8')).refresh_token" | pbcopy
```

Paste it into the environment's variables as `GRAPH_EXCEL_REFRESH_TOKEN=<token>`, save, and start a new session. Don't paste it into a chat.

`graph-excel-mcp call login_status` shows the signed-in account.

## Keep in mind

- The token opens every file you can open in SharePoint and OneDrive, for reading and writing. Anyone who can use the environment can use it, so don't put it in an environment you share.
- The value saved in the environment is not renewed, so expect it to stop working about 90 days after you signed in, and earlier when you change your password or an admin signs you out. The error then says that Microsoft refused it: sign in again and replace it.
- Your organization may refuse sign-ins from cloud addresses (Conditional Access). An admin decides that.
- Without the variable you can still sign in for one session: the agent runs `graph-excel-mcp login` and gives you a code.
- The Excel add-in tools (dropdowns, conditional formats, freeze panes) don't work here. They need the server on the computer where the workbook is open.
