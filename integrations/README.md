# Using Office Bridge from other agents

Office Bridge is a plain MCP server over stdio. Any agent that speaks MCP can use it with the
same command:

```
office-bridge mcp
```

Run `office-bridge setup` once on the computer first (see the main README).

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
command = "office-bridge"
args = ["mcp"]
```

## Gemini CLI

`~/.gemini/settings.json`

```json
{
  "mcpServers": {
    "office": { "command": "office-bridge", "args": ["mcp"] }
  }
}
```

## Cursor

`~/.cursor/mcp.json` (or `.cursor/mcp.json` in a project)

```json
{
  "mcpServers": {
    "office": { "command": "office-bridge", "args": ["mcp"] }
  }
}
```

## Anything else

Configure a stdio MCP server whose command is `office-bridge` with the argument `mcp`. Several
agents can run at the same time: they share one background daemon and see the same open
documents.

Configuration formats change between agent versions. If one of these snippets stops working,
check that agent's MCP documentation; the command itself stays the same.
