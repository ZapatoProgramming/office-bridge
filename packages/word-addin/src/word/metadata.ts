import { decodeMetadata, encodeMetadata, METADATA_NS } from "./metadata-xml.js";
import type { WordState } from "./state.js";

/** Agent metadata lives in one Custom XML Part: invisible to readers, saved with the file. */
async function parts(ctx: Word.RequestContext): Promise<Word.CustomXmlPart[]> {
  const found = ctx.document.customXmlParts.getByNamespace(METADATA_NS);
  found.load("items");
  await ctx.sync();
  return found.items;
}

export async function getMetadata(ctx: Word.RequestContext): Promise<Record<string, string>> {
  const [part] = await parts(ctx);
  if (!part) return {};
  const xml = part.getXml();
  await ctx.sync();
  return decodeMetadata(xml.value);
}

export async function setMetadata(
  ctx: Word.RequestContext,
  state: WordState,
  key: string,
  value: string | null,
): Promise<void> {
  const existing = await parts(ctx);
  const map = existing[0] ? await getMetadata(ctx) : {};
  if (value === null) delete map[key];
  else map[key] = value;

  const [first, ...extra] = existing;
  extra.forEach((p) => p.delete());
  if (Object.keys(map).length === 0) first?.delete();
  else if (first) first.setXml(encodeMetadata(map));
  else ctx.document.customXmlParts.add(encodeMetadata(map));
  await ctx.sync();
  state.metadataTouched = true;
}

export async function clearMetadata(ctx: Word.RequestContext): Promise<void> {
  (await parts(ctx)).forEach((p) => p.delete());
  await ctx.sync();
}
