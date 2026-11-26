import type { DocInfo } from "@office-bridge/core";
import { getMetadata } from "./metadata.js";
import { pageCount } from "./pdf.js";
import type { WordState } from "./state.js";

const TYPES = [
  ["primary", "Primary"],
  ["first", "FirstPage"],
  ["even", "EvenPages"],
] as const;
const MAX_SECTIONS = 20;

export function documentUrl(): string {
  return Office.context.document.url ?? "";
}

export function documentTitle(): string {
  const url = documentUrl();
  const name = url.split(/[\\/]/).pop();
  return name ? decodeURIComponent(name) : "Untitled";
}

export async function docInfo(ctx: Word.RequestContext, state: WordState): Promise<DocInfo> {
  const body = ctx.document.body;
  body.load("text");
  body.tables.load("items");
  body.inlinePictures.load("items");
  ctx.document.load("saved");
  const sections = ctx.document.sections;
  sections.load("items");
  await ctx.sync();

  const hf = sections.items.slice(0, MAX_SECTIONS).flatMap((s, i) =>
    TYPES.flatMap(([name, type]) => {
      const header = s.getHeader(type);
      const footer = s.getFooter(type);
      header.load("text");
      footer.load("text");
      return [
        { container: `header:${i + 1}:${name}`, body: header },
        { container: `footer:${i + 1}:${name}`, body: footer },
      ];
    }),
  );
  await ctx.sync();

  const saved = ctx.document.saved;
  if (saved) state.metadataTouched = false;
  const metadata = await getMetadata(ctx);
  const info: DocInfo = {
    title: documentTitle(),
    url: documentUrl(),
    empty: body.text.trim() === "" && body.tables.items.length === 0 && body.inlinePictures.items.length === 0,
    saved,
    sections: sections.items.length,
    headers_footers: hf.map((h) => ({ container: h.container, empty: h.body.text.trim() === "" })),
    metadata_keys: Object.keys(metadata),
    metadata_unsaved: state.metadataTouched && !saved,
  };
  if (state.caps.pages) {
    try {
      info.pages = await pageCount(ctx);
    } catch {
      // the pane may not be ready (e.g. document still opening)
    }
  }
  return info;
}
