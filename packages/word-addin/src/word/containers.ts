import { BridgeError } from "@office-bridge/core";

export type ParsedContainer =
  | { kind: "body" }
  | { kind: "header" | "footer"; section: number; type: "Primary" | "FirstPage" | "EvenPages" };

const TYPES = { primary: "Primary", first: "FirstPage", even: "EvenPages" } as const;

export function parseContainer(c: string): ParsedContainer {
  if (c === "body") return { kind: "body" };
  const m = /^(header|footer):(\d+):(primary|first|even)$/.exec(c);
  const section = m ? Number.parseInt(m[2]!, 10) : 0;
  if (!m || section < 1) {
    throw new BridgeError("INVALID_OP", `Unknown container "${c}". Use body, header:<n>:<primary|first|even> or footer:…`);
  }
  return { kind: m[1] as "header" | "footer", section, type: TYPES[m[3] as keyof typeof TYPES] };
}

/** The Word.Body for a container. A header/footer that has no content yet is an empty body, not an error. */
export async function resolveContainer(ctx: Word.RequestContext, c: string): Promise<Word.Body> {
  const parsed = parseContainer(c);
  if (parsed.kind === "body") return ctx.document.body;
  const sections = ctx.document.sections;
  sections.load("items");
  await ctx.sync();
  const section = sections.items[parsed.section - 1];
  if (!section) {
    throw new BridgeError("BLOCK_NOT_FOUND", `Section ${parsed.section} does not exist (the document has ${sections.items.length}).`, {
      hint: "Call document_info to see the sections and their headers/footers.",
    });
  }
  return parsed.kind === "header" ? section.getHeader(parsed.type) : section.getFooter(parsed.type);
}
