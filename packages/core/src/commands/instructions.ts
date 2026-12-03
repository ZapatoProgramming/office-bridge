/** Sent to every MCP client in `instructions`, so any agent gets the basics even without the skill. */
export const SERVER_INSTRUCTIONS = `Office Bridge edits the Word documents the user has open, live, through Office.js.
- Never create temporary files, scripts or unzip .docx files to work on an open document: use these tools.
- Start with list_documents. If none is connected and the user named or pointed to a local .docx, call open_document with its absolute path; otherwise ask the user to open the document in Word.
  If several are connected, pass doc explicitly.
- Read before editing: read_document with detail outline for large documents, then ranges with from/to.
  Ids (p12, t3) are only valid during the current Word session.
- Group changes into few apply_edits calls and use the document's own styles (list_styles).
  To change a table's cells, use update_table: it keeps the table's formatting (replace rebuilds it).
  To copy or move blocks with their formatting (a table to an appendix), use the copy and move ops.
- find searches text (regex too), including table cells, and returns block ids.
- Equations: equation blocks (LaTeX), or $…$ inside md; read_document shows them as LaTeX.
- To check layout: read_document with pages: true (page of each block) or render_pages (page images).
- STALE_BLOCK means the user edited that text after your last read: re-read, never force without asking.
- undo_last_batch undoes one agent batch at a time. run_officejs is a last resort and can't be undone that way.
- Only call save_document when the user asks (path saves as another .docx). export_pdf without path just counts pages.`;
