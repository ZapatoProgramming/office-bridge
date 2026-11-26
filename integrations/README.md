# Using Office Bridge from other agents

Office Bridge is a plain MCP server over stdio. After cloning the repository, every agent runs the
same command. Replace `/path/to/office-bridge` with the folder you cloned:

```
node /path/to/office-bridge/plugins/claude-code/server/office-bridge.mjs mcp
```

If you installed from source with `npm link`, `office-bridge mcp` works too.

Run `setup` once on the computer first (see the main README). If you don't, the server only offers a
`setup` tool, which the agent can call for you.

Then give the agent the usage rules:

- **Agents with skills:** copy `plugins/claude-code/skills/word-live/` into the agent's skills
  folder.
- **Agents without skills:** add the contents of [`AGENTS.md`](AGENTS.md) to the agent's
  instructions file (`AGENTS.md`, `GEMINI.md`, rules…).

Every agent also gets a short version of the rules from the MCP server itself (`instructions`),
even without either of these.

## Codex CLI

`~/.codex/config.toml`

```toml
[mcp_servers.office]
command = "node"
args = ["/path/to/office-bridge/plugins/claude-code/server/office-bridge.mjs", "mcp"]
```

## Gemini CLI

`~/.gemini/settings.json`

```json
{
  "mcpServers": {
    "office": {
      "command": "node",
      "args": ["/path/to/office-bridge/plugins/claude-code/server/office-bridge.mjs", "mcp"]
    }
  }
}
```

## Cursor

`~/.cursor/mcp.json` (or `.cursor/mcp.json` in a project)

```json
{
  "mcpServers": {
    "office": {
      "command": "node",
      "args": ["/path/to/office-bridge/plugins/claude-code/server/office-bridge.mjs", "mcp"]
    }
  }
}
```

## Anything else

Configure a stdio MCP server whose command is `node` with the arguments
`/path/to/office-bridge/plugins/claude-code/server/office-bridge.mjs mcp`. Several agents can run at
the same time: they share one background daemon and see the same open documents.

Configuration formats change between agent versions. If one of these snippets stops working, check
that agent's MCP documentation; the command itself stays the same.
