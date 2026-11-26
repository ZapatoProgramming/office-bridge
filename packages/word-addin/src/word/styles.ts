import type { StyleInfo } from "@office-bridge/core";

const TYPES: Record<string, StyleInfo["type"]> = {
  Paragraph: "paragraph",
  Character: "character",
  Table: "table",
  List: "list",
};

export async function listStyles(ctx: Word.RequestContext): Promise<StyleInfo[]> {
  const styles = ctx.document.getStyles();
  styles.load("items/nameLocal,items/builtIn,items/type,items/font/name");
  await ctx.sync();
  return styles.items.map((s) => {
    const info: StyleInfo = { name: s.nameLocal, builtIn: s.builtIn, type: TYPES[String(s.type)] ?? "other" };
    if (s.font?.name) info.font = s.font.name;
    return info;
  });
}
