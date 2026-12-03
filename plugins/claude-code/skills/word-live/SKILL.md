---
name: word-live
description: Edit the Word documents the user has open, live, through the Office Bridge tools (no temporary files, no unzipping .docx). Use whenever the user asks to write, draft, edit, review, restructure, format, shorten, count pages of or export a Word document, or to start one blank or based on another document, while Word is open on this computer.
---

# Editing Word documents live with Office Bridge

The user has Word open and watches every change appear as you make it. You work through the
`office` MCP tools only.

## Never

- Never create temporary files or scripts, unzip a `.docx`, or use python-docx, docx, pandoc or
  similar on a document that is open in Word. If a tool can't do something, say so.
- Never save the document unless the user asks (`save_document`).
- Never overwrite text the user just typed: `STALE_BLOCK` means re-read, and `force: true` only
  after the user agrees.

## Start

0. If the only Office Bridge tool is `setup`, it isn't set up on this computer yet. Tell the user it
   will trust a local certificate (their system asks them to confirm) and install the Word add-in,
   call `setup`, and pass on the steps it returns. In Codex, check the saved mode with the
   read-only CLI command below first. Preserve a saved choice unless the user requests a change;
   if no choice is saved, offer the optional one-time
   choice **“Autorizar automáticamente Office Bridge”** in the user's language: it authorizes
   this plugin's current and future tools, subject to Codex policy. Pass `codex_auto_approve: true`
   only if the user chooses automatic approval, `false` if they choose to ask, or omit it to
   preserve the current permissions. A request to install or edit is not consent to auto-approve.
   Do not ask again if the user already made this choice in the conversation.
1. `list_documents`.
   - None connected: if the user named or pointed to a local `.docx`, call `open_document` with
     its absolute path. It opens the file in Word with the panel connected (the first time, macOS
     may ask the user to let the agent control Word). Otherwise ask the user to open it. Don't look
     for workarounds with files.
   - `open_document` returns `needs_user` when the file is open in Word with unsaved changes: pass
     its hint on, and never ask the user to discard their changes.
   - Several connected: pass `doc` on every call. If it isn't obvious which one the user means,
     ask.
   - `cloud: true`: before the first edit, tell the user once that AutoSave may save each change
     to the file immediately.
2. Read before you write. For a long document, call `read_document` with `detail: "outline"`,
   then read only the ranges you need (`from`/`to`). Use `detail: "full"` (inline formatting,
   highlight, alignment, indents, table cell formatting) only on small ranges.
   To locate text, use `find` (literal or `regex: true`, table cells included): it returns block
   ids, `row`/`col` for cells, and context. It doesn't count as reading: read those blocks before
   editing them.
3. Ids such as `p12` or `t3` last for the current Word session. After Word reopens the document,
   read again.

## Office Bridge permissions in Codex

For a user request to inspect or change this plugin's Codex permissions, use the bundled CLI
(this is a settings task, not document editing). In the installed plugin, the script is
`../../server/office-bridge.mjs` relative to this skill's directory. Resolve the actual installed
path; for a standalone copy of these instructions, locate the user's Office Bridge checkout.

- Inspect: `node /absolute/path/to/server/office-bridge.mjs codex-approval status`.
- Enable **Autorizar automáticamente Office Bridge**, only on an explicit user choice:
  `node /absolute/path/to/server/office-bridge.mjs codex-approval approve`.
- Return to **preguntar**, on request:
  `node /absolute/path/to/server/office-bridge.mjs codex-approval prompt`.

Run from the user's project so the diagnostic includes that project's configuration layers.
Pass on the saved/effective modes, any overriding policy or per-tool exception, and the instruction
to start a new Codex session (restart the desktop app if open). If Codex cannot inspect a policy,
say that it could not be verified. Do not claim this changes an already-running conversation.
These commands modify only `plugins."office-bridge@office-bridge".mcp_servers.office.default_tools_approval_mode`.
Never change global approvals, sandbox settings or other plugins to remove a confirmation.

## Writing style

Each document can have its own writing style, and each section can have its own variation.
They are stored inside the document, so any agent or session can pick them up.

1. Before drafting or rewriting prose, call `get_metadata` with key `writing_style`.
2. If it's missing, ask the user, in their language, what writing style the document should have.
   Ask an open question with no menu of options. Save the answer:
   `set_metadata(key: "writing_style", value: JSON.stringify({ default: "<their description>", sections: {} }))`.
3. If it exists, follow it without asking again, and mention in one line which style you're using.
4. When writing inside a section, use `sections["<heading text>"]` if present, otherwise
   `default`.
5. When the user asks for a different style in one section, add or update that section's entry.
   When they change the overall style, update `default`. Nothing here is fixed. If you rename a
   heading, move its entry to the new text.

The style is saved with the file when the user saves the document. Until then it lives only in
the open document.

## Editing

- Group related changes into one `apply_edits` call. The whole batch is validated first. If an op
  fails, the batch rolls back by default.
- Use the document's own styles: `list_styles`. Built-in ids such as `Heading1`, `Title`, `Quote`,
  `Caption`, `TableGrid` and `GridTable4_Accent1` work in any Word language. A style that doesn't
  exist is an error, never a silent substitution.
- Headings carry the document's numbering. Don't type "1.2" into heading text if the style already
  numbers it.
- Prefer `md` for inline formatting: `"**Lead-in:** rest of the sentence"`. Use `runs` only for
  formatting `md` can't express (color, size, font, highlight, character style).
- To change a table's content, use `update_table`, never `replace`: it keeps the table's borders,
  shading and widths. Pass `cells` (`{ "row": 1, "col": 2, "text": "…" }`, counting from 0) for a few
  cells, or `rows` with the whole table as `read_document` returned it, edited. With `rows`, rows and
  columns are added or removed at the end, and cells whose text you didn't change are left alone.
- New blocks take only the formatting you give them: inserting next to a highlighted or bold
  paragraph doesn't copy that onto them.
- Lists: a `list_item` with `style` stays a list item. To add items to a list somewhere else
  (numbering continues), pass `continue_list` with the id of one of its items; `read_document`
  gives each item a `list_id`, the same for items of the same list.
- Equations: an `equation` block with `latex` (or `omml`) is a display equation, centered unless
  `align` says otherwise. Inline, write `$…$` in `md` (`"Sea $p_i$ la probabilidad"`) or a run with
  `math: true`. `read_document` and `find` show equations as LaTeX.
- To copy or move blocks with all their formatting (a table to an appendix, a section elsewhere),
  use the `copy` and `move` ops (`ids`, or `from`/`to`, then `position` and `anchor` or
  `container`). Moved blocks keep their ids. Don't rebuild a table by hand to move it.
- Images take `align` (left, center, right).
- Word merges two tables that touch. When a delete or move would leave two tables together, one
  empty paragraph stays between them; the result lists it in `kept_empty`.
- `follow` scrolls Word to your last edit, unless the user is active. The result says
  `follow_skipped` when it held back.

```jsonc
// apply_edits
{ "ops": [
  { "op": "insert", "position": "after", "anchor": "p12", "blocks": [
    { "type": "heading", "level": 2, "text": "Results" },
    { "type": "paragraph", "md": "We measured **three** things." },
    { "type": "list_item", "kind": "bullet", "md": "**Speed:** 2× faster" },
    { "type": "table", "header_rows": 1, "style": "GridTable4_Accent1", "rows": [
      [{ "text": "Metric" }, { "text": "Value" }],
      [{ "text": "Speed" }, { "text": "2×" }] ] },
    { "type": "paragraph", "style": "Caption", "md": "*Note.* Values from the last run." } ] },
  { "op": "update", "id": "p20", "md": "Rewritten sentence." },
  { "op": "update_table", "id": "t2", "cells": [{ "row": 1, "col": 1, "text": "36.9" }] },
  { "op": "insert", "position": "after", "anchor": "p22", "blocks": [
    { "type": "equation", "latex": "\\bar{x} = \\frac{1}{n}\\sum_{i=1}^{n} x_i" },
    { "type": "paragraph", "md": "donde $x_i$ es cada medición." } ] },
  { "op": "move", "ids": ["t4"], "position": "after", "anchor": "p90" },
  { "op": "delete", "from": "p31", "to": "p35" }
] }
```

## Starting a document

- `new_document` with no `from` opens a blank document. With `from` (an absolute path to a
  `.docx`) it reuses that document's styles, theme, header, footer and logo. Ask the user what to
  keep from it if they haven't said:
  - `keep`: the whole text, as a starting draft;
  - `outline`: only its headings, as a skeleton;
  - `clear`: only the formatting.
- `new_window` opens a new Word window, and its panel opens and connects by itself. If the result
  is `waiting_for_panel`, follow its hint, then call `list_documents`.
- The base document's agent metadata (such as its writing style) is not copied. If the base had a
  `writing_style`, offer to reuse it.

## Length, layout and export

- Page limit: after large changes, check with `export_pdf` without `path` (it only counts pages)
  or `document_info`. To shorten, cut repetition first, not the explanations.
- Which page a block is on: `read_document` with `pages: true`. To see the layout (a figure or
  table split across pages, blank pages), `render_pages` returns the pages as images, up to 8 at a
  time.
- To give the user a PDF, call `export_pdf` with an absolute `path` they agreed to. If it answers
  that Word rendered another document, ask the user to bring this document's window to the front.

## Saving

- Only when the user asks. `save_document` saves in place; for a document never saved, `name`
  suggests the file name in Word's dialog.
- "Save it as X": pass `path` (absolute, `.docx`). Word keeps editing the new file. An existing
  file is replaced only with `overwrite: true`, after asking the user. The first time Word saves
  into a folder, macOS may ask the user to grant Word access to it: tell them to look at Word.

## Undo

- When the user asks to undo what you did, call `undo_last_batch`. Call it again to go back one
  more batch.
- If it answers `STALE_BLOCK`, tell the user which parts they edited since, and ask before
  passing `force: true`.

## Escape hatch

`run_officejs` runs Office.js code in Word. Use it only when no other tool can do the job, say why
in `reason`, and warn the user that this change can't be undone with `undo_last_batch`. What it
changes isn't taken for the user's edits, but read those blocks again before editing them.
