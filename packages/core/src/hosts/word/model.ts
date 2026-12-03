import { z } from "zod";

/* ───────────── Inline content ───────────── */

export const Run = z
  .object({
    text: z.string(),
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    underline: z.boolean().optional(),
    strike: z.boolean().optional(),
    superscript: z.boolean().optional(),
    subscript: z.boolean().optional(),
    color: z
      .string()
      .regex(/^#?[0-9a-fA-F]{6}$/, "Use a hex color such as #1F4E79")
      .optional(),
    highlight: z.string().optional().describe("Highlight color name (Yellow, Green…) or hex"),
    font: z.string().optional(),
    size: z.number().positive().max(400).optional().describe("Font size in points"),
    char_style: z.string().optional().describe("Character style name"),
    link: z.string().optional().describe("Hyperlink URL"),
    math: z
      .boolean()
      .optional()
      .describe("The text is a LaTeX equation shown inline, e.g. { text: \"p_i\", math: true }"),
  })
  .strict();
export type Run = z.infer<typeof Run>;

const contentFields = {
  text: z.string().optional().describe("Plain text"),
  runs: z.array(Run).optional().describe("Text with inline formatting (canonical form)"),
  md: z
    .string()
    .optional()
    .describe("Shorthand: **bold**, *italic*, `code`, [text](url), $inline LaTeX math$; backslash escapes a marker"),
};

export interface Content {
  text?: string | undefined;
  runs?: Run[] | undefined;
  md?: string | undefined;
}

function contentCount(c: Content): number {
  return (c.text !== undefined ? 1 : 0) + (c.runs !== undefined ? 1 : 0) + (c.md !== undefined ? 1 : 0);
}

const exactlyOne = (c: Content) => contentCount(c) === 1;
const atMostOne = (c: Content) => contentCount(c) <= 1;
const EXACTLY_ONE_MSG = "Give exactly one of text, runs or md";

export const Align = z.enum(["left", "center", "right", "justify"]);
export type Align = z.infer<typeof Align>;

export const Container = z
  .string()
  .regex(/^(body|(header|footer):\d+:(primary|first|even))$/, "Use body, header:<section>:<primary|first|even> or footer:…");
export type Container = z.infer<typeof Container>;

/* ───────────── Write blocks ───────────── */

export const HeadingBlock = z
  .object({
    type: z.literal("heading"),
    level: z.number().int().min(1).max(9),
    style: z.string().optional().describe("Defaults to the built-in Heading <level> style"),
    ...contentFields,
  })
  .strict()
  .refine(exactlyOne, EXACTLY_ONE_MSG);

export const ParagraphBlock = z
  .object({
    type: z.literal("paragraph"),
    style: z.string().optional(),
    align: Align.optional(),
    ...contentFields,
  })
  .strict()
  .refine(exactlyOne, EXACTLY_ONE_MSG);

export const ListItemBlock = z
  .object({
    type: z.literal("list_item"),
    kind: z.enum(["bullet", "number"]),
    level: z.number().int().min(0).max(8).default(0),
    style: z.string().optional().describe("Paragraph style for the item; it stays a list item"),
    continue_list: z
      .string()
      .optional()
      .describe("Id of a list item anywhere in the document: join its list (numbering, bullets, indents)"),
    ...contentFields,
  })
  .strict()
  .refine(exactlyOne, EXACTLY_ONE_MSG);

const cellFields = {
  ...contentFields,
  fill: z
    .string()
    .regex(/^#?[0-9a-fA-F]{6}$/)
    .optional()
    .describe("Cell shading, hex"),
  align: Align.optional(),
};

export const Cell = z.object(cellFields).strict().refine(atMostOne, "Give at most one of text, runs or md");
export type Cell = z.infer<typeof Cell>;

export const CellEdit = z
  .object({
    row: z.number().int().min(0).describe("0-based row"),
    col: z.number().int().min(0).describe("0-based column"),
    ...cellFields,
  })
  .strict()
  .refine(atMostOne, "Give at most one of text, runs or md");
export type CellEdit = z.infer<typeof CellEdit>;

export const TableBlock = z
  .object({
    type: z.literal("table"),
    rows: z.array(z.array(Cell).min(1)).min(1),
    header_rows: z.number().int().min(0).optional(),
    style: z.string().optional().describe("Table style name"),
    widths: z.array(z.number().positive()).optional().describe("Column widths in points"),
  })
  .strict();

export const ImageSource = z.union([
  z.object({ path: z.string().describe("Absolute path to a local image") }).strict(),
  z.object({ base64: z.string() }).strict(),
]);

export const ImageBlock = z
  .object({
    type: z.literal("image"),
    source: ImageSource,
    width_pt: z.number().positive().optional(),
    alt_text: z.string(),
    align: Align.optional(),
  })
  .strict();

export const EquationBlock = z
  .object({
    type: z.literal("equation"),
    latex: z.string().min(1).optional().describe("The equation in LaTeX, e.g. \\frac{a}{b} or \\sum_{i=1}^{n} x_i"),
    omml: z.string().min(1).optional().describe("Or Office Math Markup (an m:oMath element), for anything LaTeX can't express"),
    align: z.enum(["left", "center", "right"]).optional().describe("Defaults to center"),
  })
  .strict()
  .refine((b) => (b.latex === undefined) !== (b.omml === undefined), "Give exactly one of latex or omml");

export const PageBreakBlock = z.object({ type: z.literal("page_break") }).strict();

export const WriteBlock = z.discriminatedUnion("type", [
  HeadingBlock,
  ParagraphBlock,
  ListItemBlock,
  TableBlock,
  ImageBlock,
  EquationBlock,
  PageBreakBlock,
]);
export type WriteBlock = z.infer<typeof WriteBlock>;

/* ───────────── Operations ───────────── */

const force = z.boolean().optional().describe("Overwrite even if the user edited the block since your last read");

export const InsertOp = z
  .object({
    op: z.literal("insert"),
    position: z.enum(["before", "after", "start", "end"]),
    anchor: z.string().optional().describe("Block id; required for before/after"),
    container: Container.optional().describe("For start/end; defaults to body"),
    blocks: z.array(WriteBlock).min(1),
  })
  .strict();

export const UpdateOp = z
  .object({
    op: z.literal("update"),
    id: z.string(),
    style: z.string().optional(),
    align: Align.optional(),
    ...contentFields,
    force,
  })
  .strict()
  .refine(atMostOne, "Give at most one of text, runs or md");

export const ReplaceOp = z
  .object({
    op: z.literal("replace"),
    id: z.string(),
    blocks: z.array(WriteBlock).min(1),
    force,
  })
  .strict();

export const DeleteOp = z
  .object({
    op: z.literal("delete"),
    ids: z.array(z.string()).min(1).optional(),
    from: z.string().optional(),
    to: z.string().optional(),
    force,
  })
  .strict();

export const FindReplaceOp = z
  .object({
    op: z.literal("find_replace"),
    find: z.string().min(1),
    replace: z.string(),
    scope: z.object({ from: z.string(), to: z.string() }).strict().optional(),
    container: Container.optional(),
    match_case: z.boolean().optional(),
    whole_word: z.boolean().optional(),
    force,
  })
  .strict();

export const UpdateTableOp = z
  .object({
    op: z.literal("update_table"),
    id: z.string().describe("Table id (t<n>)"),
    rows: z
      .array(z.array(Cell).min(1))
      .min(1)
      .optional()
      .describe(
        "The whole table, as read_document returns it. Rows and columns are added or removed at the end to match. " +
          "A cell with the same text, or with no text/runs/md, keeps its content and formatting",
      ),
    cells: z.array(CellEdit).min(1).optional().describe("Only these cells, by row and col"),
    header_rows: z.number().int().min(0).optional(),
    force,
  })
  .strict()
  .refine((o) => (o.rows === undefined) !== (o.cells === undefined), "Give either rows or cells");

const blocksSource = {
  ids: z.array(z.string()).min(1).optional().describe("Blocks to take, in document order"),
  from: z.string().optional().describe("Or a range: first block"),
  to: z.string().optional().describe("Last block of the range"),
};
const destination = {
  position: z.enum(["before", "after", "start", "end"]),
  anchor: z.string().optional().describe("Block id; required for before/after"),
  container: Container.optional().describe("For start/end; defaults to body"),
};

export const CopyOp = z
  .object({ op: z.literal("copy"), ...blocksSource, ...destination })
  .strict()
  .describe("Copy blocks (tables keep borders, shading, widths and cell styles) to another place");

export const MoveOp = z
  .object({ op: z.literal("move"), ...blocksSource, ...destination, force })
  .strict()
  .describe("Move blocks, with all their formatting, to another place");

export const Op = z.discriminatedUnion("op", [
  InsertOp,
  UpdateOp,
  UpdateTableOp,
  ReplaceOp,
  DeleteOp,
  FindReplaceOp,
  CopyOp,
  MoveOp,
]);
export type Op = z.infer<typeof Op>;

export const DocId = z.string().describe("Document id from list_documents (optional when only one is connected)");

export const ApplyEditsInput = z.object({
  doc: DocId.optional(),
  ops: z.array(Op).min(1).max(200),
  follow: z.boolean().default(true).describe("Scroll Word to the last edited block, unless the user is active"),
  on_error: z
    .enum(["rollback", "stop"])
    .default("rollback")
    .describe("rollback: undo the partial batch on failure; stop: keep what was applied"),
});
export type ApplyEditsInput = z.infer<typeof ApplyEditsInput>;

export const ReadDocumentInput = z.object({
  doc: DocId.optional(),
  container: Container.default("body"),
  detail: z
    .enum(["outline", "text", "full"])
    .default("text")
    .describe(
      "outline: headings only; text: every block with style and text; full: adds inline formatting, indents and table cell formatting (slow)",
    ),
  from: z.string().optional().describe("Start at this block id (inclusive)"),
  to: z.string().optional().describe("Stop at this block id (inclusive)"),
  limit: z.number().int().min(1).max(1000).default(200),
  pages: z
    .boolean()
    .default(false)
    .describe("Add the page each block starts on (Word desktop); useful with a page limit"),
});
export type ReadDocumentInput = z.infer<typeof ReadDocumentInput>;

export const ContentMode = z.enum(["keep", "outline", "clear"]);
export type ContentMode = z.infer<typeof ContentMode>;

/* ───────────── Read results (host → agent) ───────────── */

interface ReadContent {
  text?: string;
  runs?: Run[];
}

/** Paragraph formatting, in detail full (points; only what isn't the default). */
export interface ReadParaFormat {
  align?: Align;
  indent_left?: number;
  indent_first_line?: number;
}

export interface ReadCell {
  text: string;
  runs?: Run[];
  fill?: string;
  align?: Align;
}

/** Common to every block: the page it starts on, when read with pages: true. */
interface ReadCommon {
  id: string;
  page?: number;
}

export type ReadBlock = ReadCommon &
  (
    | ({ type: "heading"; level: number; style: string } & ReadContent & ReadParaFormat)
    | ({ type: "paragraph"; style: string } & ReadContent & ReadParaFormat)
    | ({ type: "list_item"; kind: "bullet" | "number"; level: number; style: string; list_id?: number } & ReadContent &
        ReadParaFormat)
    | { type: "table"; style?: string; header_rows: number; rows: ReadCell[][] }
    | { type: "image"; alt_text?: string; width_pt?: number; align?: Align }
    | { type: "equation"; latex: string; align?: Align }
    | { type: "page_break" }
    | { type: "opaque"; kind: string; summary: string }
  );

export interface ReadResult {
  container: string;
  detail: "outline" | "text" | "full";
  blocks: ReadBlock[];
  /** Id to pass as `from` to continue reading, when more blocks remain. */
  next?: string;
}

export interface StyleInfo {
  name: string;
  builtIn: boolean;
  type: "paragraph" | "character" | "table" | "list" | "other";
  font?: string;
}

/**
 * Locale-independent built-in style ids accepted in `style` fields in addition to the document's
 * local style names (so "Heading1" works in a Spanish Word where the local name is "Título 1").
 */
export const BUILT_IN_STYLE_RE =
  /^(Normal|Heading[1-9]|Toc[1-9]|Title|Subtitle|Quote|IntenseQuote|Caption|Header|Footer|FootnoteText|EndnoteText|NoSpacing|ListParagraph|Strong|Emphasis|SubtleEmphasis|IntenseEmphasis|SubtleReference|IntenseReference|BookTitle|Hyperlink|Bibliography|TocHeading|TableGrid|TableGridLight|PlainTable[1-5]|(GridTable|ListTable)[1-7](Light|Dark|Colorful)?(_Accent[1-6])?)$/;
