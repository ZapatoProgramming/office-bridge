# Office Bridge

Office Bridge lets a coding agent such as Claude Code, Codex, Gemini CLI or Cursor edit the Word
document you have open, while you watch the changes appear in Word. The agent writes directly into
the document. It doesn't create temporary files or scripts, or unzip the `.docx`.

```
agent ──MCP──▶ office-bridge (local daemon) ──▶ Word panel (Office.js) ──▶ your document
```

The agent can read the document, write and format it, edit tables, undo its own changes in one
step, start a document from another one as a template, and count pages or export a PDF. It won't
overwrite text you're typing.

## Requirements

- Word for Microsoft 365 on macOS or Windows, a recent version. Tested on Word for Mac.
- [Node.js](https://nodejs.org) 22.19 or newer, with `node` on your PATH.

## Install in Claude Code

1. Add the plugin:

   ```
   /plugin marketplace add ZapatoProgramming/office-bridge
   /plugin install office-bridge@office-bridge
   ```

2. Start a new session and ask Claude: **"Set up Office Bridge."** Claude creates a certificate for
   `localhost` and your system asks you to trust it. Word only loads add-ins over HTTPS. Then Claude
   installs the Word add-in. On a Mac, if macOS blocks copying the add-in into Word's folder, Finder
   opens with the steps to copy it yourself.
3. Quit Word completely and open it again.
4. In Claude Code, run `/mcp` and reconnect `office`, or start a new session.

## Install in Codex

Use a recent Codex CLI (tested with `0.172.0`). Run these commands in your terminal:

```sh
codex plugin marketplace add ZapatoProgramming/office-bridge --ref main
codex plugin add office-bridge@office-bridge
```

This installs the bundled server and the `word-live` skill. No cloning, build, or manual MCP
configuration is needed.

1. Start a new Codex session (restart the desktop app if it was open) and ask: **"Set up Office
   Bridge."** On first setup, your system asks you to trust the local HTTPS certificate, then
   Office Bridge installs the Word add-in.
2. Quit Word completely and open it again.
3. Start a new Codex session and ask it to open a local Word document. In the CLI, `/mcp` shows
   the `office` tools.

If Office Bridge `0.2.0` or later is already set up for Claude Code on this computer, you can skip the
Word setup: both agents share the same add-in and background daemon.

If `codex plugin` is unavailable, update your Codex CLI or use the
[manual MCP setup](integrations/README.md#codex-manual-mcp-setup).

To check the installation:

```sh
codex plugin list --marketplace office-bridge
```

## Install for other agents

```sh
git clone https://github.com/ZapatoProgramming/office-bridge.git
node office-bridge/plugins/claude-code/server/office-bridge.mjs setup
```

No build is needed. Then add an MCP server to your agent with the command `node` and the arguments
`/full/path/to/office-bridge/plugins/claude-code/server/office-bridge.mjs mcp`. See
[integrations/README.md](integrations/README.md) for manual Codex setup, Gemini CLI and Cursor.

## Update in Claude Code

Run these commands in your terminal:

```sh
claude plugin marketplace update office-bridge
claude plugin update office-bridge@office-bridge
```

Start a new Claude Code session to load the update. When upgrading from `0.1.0` to `0.2.0`,
ask Claude to **"Set up Office Bridge"** again, then quit Word completely and reopen it. This
updates the Word add-in so documents can open with the panel already connected.

## Update in Codex

```sh
codex plugin marketplace upgrade office-bridge
codex plugin add office-bridge@office-bridge
```

Start a new Codex session after updating; restart the desktop app if it was open. When upgrading
from `0.1.0`, ask Codex to **"Set up Office Bridge"** again, then restart Word.

## Use

Ask the agent to open a document ("open ~/Documents/report.docx") and it opens in Word with the
Office Bridge panel already connected. To do that, the agent writes a small auto-open marker into
the `.docx`. Word keeps it when you save, so the panel opens by itself the next time too. The first
time, macOS may ask you to let the agent control Word. You can also open a document yourself and
click **Home → Office Bridge**.

Keep the Office Bridge panel open in each document you want the agent to work on, and ask for things
in plain words:

- "Read this document and tighten section 3; keep it under 10 pages."
- "Start a new document from `~/Documents/template.docx`, keeping only its headings."
- "Undo your last change."

The agent asks you once what writing style the document should have, and saves it in the document.
Nothing is saved to disk unless you ask.

## Commands

Run them with `node /path/to/office-bridge.mjs <command>`, or as `office-bridge <command>` if you
installed from source.

| Command | What it does |
|---|---|
| `setup` | Installs or repairs the certificate and the add-in |
| `status` | Shows the state of the daemon, the certificate and the add-in |
| `start` / `stop` | Starts or stops the background daemon (agents start it on their own) |
| `uninstall` | Removes the add-in, the certificate and `~/.office-bridge` |

## Troubleshooting

- **The panel says Office Bridge isn't running.** Start your agent, or run `start`.
- **The panel is blank or shows a certificate error.** Run `status`, then `setup` again.
- **The add-in isn't in Word.** Quit Word completely and reopen it. On Mac, also look under
  **Home → Add-ins**.
- **A document opens with an empty panel, or without one.** If you installed Office Bridge before
  documents could open with the panel, run `setup` again and restart Word.
- **The agent can't start the server.** It needs `node` on the PATH it was launched with. If you use
  nvm, start the agent from a terminal, or use the full path that `which node` prints.
- **Logs** are in `~/.office-bridge/logs/`.

## Security

Everything runs on your computer. The daemon only listens on `127.0.0.1`. Only the add-in's own page
can connect to it, and agents need a token stored in `~/.office-bridge/` that only you can read. The
certificate authority that `setup` trusts is created on your computer and is used only for
`localhost`. `uninstall` removes it.

## Development

```sh
npm install
npm run build      # every package, plus the plugin bundle in plugins/claude-code/server/
npm test           # unit tests
cd packages/bridge && npm link   # optional: the office-bridge command, from source
```

`npm run build` regenerates `plugins/claude-code/server/`, the bundle the plugin runs. Commit it
along with the code, because the plugin installs straight from the repository without building.

Before publishing an update, bump the plugin manifest and package versions, update the internal
dependencies and lockfile, and rebuild. Claude Code uses the plugin version to detect updates;
the bridge version also lets it replace an older running daemon.

The shared plugin lives in `plugins/claude-code/`. Claude reads `.claude-plugin/plugin.json` and
`.mcp.json`; Codex reads the portable `plugin.json` and `mcp.json`. The build generates the
portable manifest from the Claude manifest so their versions stay in sync. Commit it along with
the bundle. Codex's MCP entry sets its working directory to the installed plugin folder.

The code is split into three packages:

- `packages/core` holds the document model and every tool. It depends on nothing but zod.
- `packages/word-addin` is the Word panel.
- `packages/bridge` holds the daemon and the CLI.

To support another agent you only need configuration. Supporting another Office app means adding a
model under `core/src/hosts/` and an adapter in the add-in.
