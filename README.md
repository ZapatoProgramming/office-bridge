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
- [Node.js](https://nodejs.org) 22.19 or newer.

## Install

```sh
git clone https://github.com/ZapatoProgramming/office-bridge.git office-bridge
cd office-bridge
npm install
npm run build
cd packages/bridge && npm link && cd ../..   # puts the office-bridge command on your PATH
office-bridge setup
```

`setup` creates a certificate for `localhost` and asks your system to trust it. Word only loads
add-ins over HTTPS. Then it installs the add-in in Word. On a Mac, if macOS blocks it from copying
the add-in into Word's folder, it opens Finder and prints the steps to copy the file yourself.

Then quit Word completely, open it again, open a document and click **Home → Office Bridge**.

### Connect your agent

**Claude Code:** add the plugin, then start a new session:

```
/plugin marketplace add /path/to/office-bridge
/plugin install office-bridge@office-bridge
```

**Other agents:** add an MCP server whose command is `office-bridge mcp`. See
[integrations/README.md](integrations/README.md) for Codex, Gemini CLI and Cursor.

If you installed Node with nvm and the agent can't find `office-bridge`, use the full path that
`which office-bridge` prints.

## Use

Keep the Office Bridge panel open in each document you want the agent to work on, and ask for things
in plain words:

- "Read this document and tighten section 3; keep it under 10 pages."
- "Start a new document from `~/Documents/template.docx`, keeping only its headings."
- "Undo your last change."

The agent asks you once what writing style the document should have, and saves it in the document.
Nothing is saved to disk unless you ask.

## Commands

| Command | What it does |
|---|---|
| `office-bridge setup` | Installs or repairs the certificate and the add-in |
| `office-bridge status` | Shows the state of the daemon, the certificate and the add-in |
| `office-bridge start` / `stop` | Starts or stops the background daemon (agents start it on their own) |
| `office-bridge uninstall` | Removes the add-in, the certificate and `~/.office-bridge` |

## Troubleshooting

- **The panel says Office Bridge isn't running.** Start your agent, or run `office-bridge start`.
- **The panel is blank or shows a certificate error.** Run `office-bridge status`, then
  `office-bridge setup` again.
- **The add-in isn't in Word.** Quit Word completely and reopen it. On Mac, also look under
  **Home → Add-ins**.
- **Logs** are in `~/.office-bridge/logs/`.

## Security

Everything runs on your computer. The daemon only listens on `127.0.0.1`. Only the add-in's own page
can connect to it, and agents need a token stored in `~/.office-bridge/` that only you can read. The
certificate authority that `setup` trusts is created on your computer and is used only for
`localhost`. `office-bridge uninstall` removes it.

## Development

```sh
npm run build      # every package
npm test           # unit tests
```

The code is split into three packages:

- `packages/core` holds the document model and every tool. It depends on nothing but zod.
- `packages/word-addin` is the Word panel.
- `packages/bridge` holds the daemon and the CLI.

To support another agent you only need configuration. Supporting another Office app means adding a
model under `core/src/hosts/` and an adapter in the add-in.
