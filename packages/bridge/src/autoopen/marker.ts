import { randomUUID } from "node:crypto";
import { BridgeError } from "@office-bridge/core";
import { strFromU8, strToU8, unzipSync, zipSync, type Unzipped } from "fflate";
import { officeVersion } from "../cli/manifest.js";

/**
 * The auto-open marker: the web extension parts that tell Word to open the Office Bridge panel with
 * a document. The format is the one Word itself writes for this add-in (see the 2026-11-30 design).
 * XML is edited as text: Node has no DOM, and Word always uses the we:/wetp: prefixes.
 */

export interface MarkerOptions {
  addinId: string;
  /** Package semver ("0.1.0"); the reference uses Office's four-part form. */
  version: string;
}

const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const NS_PKG_RELS = "http://schemas.openxmlformats.org/package/2006/relationships";
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const NS_WE = "http://schemas.microsoft.com/office/webextensions/webextension/2010/11";
const NS_WETP = "http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11";
const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL_TASKPANES = "http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes";
const REL_WEBEXT = "http://schemas.microsoft.com/office/2011/relationships/webextension";
const REL_DOCUMENT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
const CT_TASKPANES = "application/vnd.ms-office.webextensiontaskpanes+xml";
const CT_WEBEXT = "application/vnd.ms-office.webextension+xml";
const CT_DOCUMENT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
const CT_SETTINGS = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml";
const REL_SETTINGS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings";
const SETTINGS = "word/settings.xml";
const AUTO_SHOW = "Office.AutoShowTaskpaneWithDocument";
const AUTO_SHOW_PROPERTY = `<we:property name="${AUTO_SHOW}" value="true"/>`;

const CONTENT_TYPES = "[Content_Types].xml";
const ROOT_RELS = "_rels/.rels";
const DOCUMENT = "word/document.xml";
const DEFAULT_TASKPANES = "word/webextensions/taskpanes.xml";

/** Caps on what unpacking may allocate, from the sizes the zip declares, checked before inflating. */
export interface UnpackLimits {
  maxEntries: number;
  maxTotalBytes: number;
}

/** Far above any real Word document, far below what would take the daemon down. */
export const DEFAULT_LIMITS: UnpackLimits = { maxEntries: 10_000, maxTotalBytes: 512 * 1024 * 1024 };

/** Adds the marker, or completes a partial one. `changed: false` returns the input bytes untouched. */
export function markPackage(
  pkg: Uint8Array,
  opts: MarkerOptions,
  limits: UnpackLimits = DEFAULT_LIMITS,
): { bytes: Uint8Array; changed: boolean } {
  const files = unpack(pkg, limits);
  const edit = new PackageEdit(files);
  const addinId = opts.addinId.toLowerCase();

  const ours = Object.keys(files).find(
    (name) => /^word\/webextensions\/webextension\d+\.xml$/.test(name) && referenceId(edit.text(name)) === addinId,
  );
  const webext = ours ?? edit.freeName("word/webextensions/webextension", ".xml");
  if (ours) edit.set(ours, withVersion(withAutoShow(edit.text(ours)), officeVersion(opts.version)));
  else edit.set(webext, newWebExtension(opts));
  edit.override(`/${webext}`, CT_WEBEXT);

  const taskpanes = edit.taskpanesPath();
  edit.override(`/${taskpanes}`, CT_TASKPANES);
  const panesRels = relsPathFor(taskpanes);
  const relId = edit.relationship(panesRels, REL_WEBEXT, relativeTarget(taskpanes, webext));
  edit.set(taskpanes, withVisiblePane(edit.text(taskpanes) || emptyTaskpanes(), relId));

  return edit.changed ? { bytes: zipSync(files), changed: true } : { bytes: pkg, changed: false };
}

/**
 * A minimal blank .docx, without marker. Word fills its styles from Normal.dotm (design §3); the
 * settings part only says "current Word", since without it Word opens it in Compatibility Mode.
 */
export function blankPackage(): Uint8Array {
  return zipSync({
    [CONTENT_TYPES]: strToU8(
      `${XML_DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        `<Override PartName="/${DOCUMENT}" ContentType="${CT_DOCUMENT}"/>` +
        `<Override PartName="/${SETTINGS}" ContentType="${CT_SETTINGS}"/></Types>`,
    ),
    [ROOT_RELS]: strToU8(
      `${XML_DECL}<Relationships xmlns="${NS_PKG_RELS}">` +
        `<Relationship Id="rId1" Type="${REL_DOCUMENT}" Target="${DOCUMENT}"/></Relationships>`,
    ),
    [DOCUMENT]: strToU8(`${XML_DECL}<w:document xmlns:w="${NS_W}"><w:body><w:p/></w:body></w:document>`),
    "word/_rels/document.xml.rels": strToU8(
      `${XML_DECL}<Relationships xmlns="${NS_PKG_RELS}">` +
        `<Relationship Id="rId1" Type="${REL_SETTINGS}" Target="settings.xml"/></Relationships>`,
    ),
    [SETTINGS]: strToU8(
      `${XML_DECL}<w:settings xmlns:w="${NS_W}"><w:compat>` +
        '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>' +
        "</w:compat></w:settings>",
    ),
  });
}

function unpack(pkg: Uint8Array, limits: UnpackLimits): Unzipped {
  let files: Unzipped;
  let entries = 0;
  let total = 0;
  let compressed = 0;
  try {
    // Checked before anything is inflated, against what fflate will really allocate: a deflated
    // entry inflates into a buffer of its declared size, a stored one is copied at its stored size.
    files = unzipSync(pkg, {
      filter: (file) => {
        if (file.compression === 0 && file.size !== file.originalSize) {
          throw new BridgeError("INVALID_OP", "The file isn't a Word document (.docx): its package is malformed.");
        }
        entries += 1;
        total += file.compression === 0 ? file.size : file.originalSize;
        compressed += file.size;
        if (compressed > pkg.length) {
          // Entries can only add up to more than the file when they overlap: a crafted package.
          throw new BridgeError("INVALID_OP", "The file isn't a Word document (.docx): its package is malformed.");
        }
        if (entries > limits.maxEntries || total > limits.maxTotalBytes) {
          throw new BridgeError("INVALID_OP", "The file is too large to add the auto-open marker to.");
        }
        return true;
      },
    });
  } catch (e) {
    if (e instanceof BridgeError) throw e;
    throw new BridgeError("INVALID_OP", "The file isn't a Word document (.docx): it can't be read as a package.");
  }
  if (!files[DOCUMENT] || !files[CONTENT_TYPES] || !files[ROOT_RELS]) {
    throw new BridgeError("INVALID_OP", "The file isn't a Word document (.docx): word/document.xml is missing.");
  }
  return files;
}

/** Text edits on the unzipped package, remembering whether anything actually changed. */
class PackageEdit {
  changed = false;

  constructor(private readonly files: Unzipped) {}

  text(name: string): string {
    const bytes = this.files[name];
    return bytes ? strFromU8(bytes) : "";
  }

  set(name: string, xml: string): void {
    if (this.files[name] && this.text(name) === xml) return;
    this.files[name] = strToU8(xml);
    this.changed = true;
  }

  freeName(prefix: string, suffix: string): string {
    for (let n = 1; ; n++) if (!this.files[`${prefix}${n}${suffix}`]) return `${prefix}${n}${suffix}`;
  }

  override(partName: string, contentType: string): void {
    const ct = this.text(CONTENT_TYPES);
    if (ct.includes(`PartName="${partName}"`)) return;
    this.set(CONTENT_TYPES, ct.replace("</Types>", `<Override PartName="${partName}" ContentType="${contentType}"/></Types>`));
  }

  /** The task panes part the root relationships point at, adding the relationship when missing. */
  taskpanesPath(): string {
    const existing = relationships(this.text(ROOT_RELS)).find((r) => r.type === REL_TASKPANES);
    if (existing) return existing.target.replace(/^\//, "");
    this.relationship(ROOT_RELS, REL_TASKPANES, DEFAULT_TASKPANES);
    return DEFAULT_TASKPANES;
  }

  /** Id of the relationship of this type and target in a .rels part, adding it (and the part) when missing. */
  relationship(relsPath: string, type: string, target: string): string {
    const xml = this.text(relsPath) || `${XML_DECL}<Relationships xmlns="${NS_PKG_RELS}"></Relationships>`;
    const rels = relationships(xml);
    const found = rels.find((r) => r.type === type && r.target === target);
    if (found) return found.id;
    const taken = new Set(rels.map((r) => r.id));
    let n = 1;
    while (taken.has(`rId${n}`)) n++;
    const rel = `<Relationship Id="rId${n}" Type="${type}" Target="${target}"/>`;
    this.set(
      relsPath,
      /<Relationships\b[^>]*\/>/.test(xml)
        ? xml.replace(/<Relationships\b([^>]*)\/>/, `<Relationships$1>${rel}</Relationships>`)
        : xml.replace("</Relationships>", `${rel}</Relationships>`),
    );
    return `rId${n}`;
  }
}

interface Rel {
  id: string;
  type: string;
  target: string;
}

function relationships(xml: string): Rel[] {
  return [...xml.matchAll(/<Relationship\b[^>]*>/g)].map((m) => ({
    id: attr(m[0], "Id") ?? "",
    type: attr(m[0], "Type") ?? "",
    target: attr(m[0], "Target") ?? "",
  }));
}

function attr(tag: string, name: string): string | undefined {
  return new RegExp(`\\s${name}="([^"]*)"`).exec(tag)?.[1];
}

function referenceId(webextXml: string): string | undefined {
  const tag = /<we:reference\b[^>]*>/.exec(webextXml)?.[0];
  return tag ? attr(tag, "id")?.toLowerCase() : undefined;
}

function relsPathFor(part: string): string {
  const slash = part.lastIndexOf("/");
  return `${part.slice(0, slash + 1)}_rels/${part.slice(slash + 1)}.rels`;
}

/** Target of `part` relative to the folder of `from` (both in the same folder here). */
function relativeTarget(from: string, part: string): string {
  const dir = from.slice(0, from.lastIndexOf("/") + 1);
  return part.startsWith(dir) ? part.slice(dir.length) : `/${part}`;
}

function newWebExtension(opts: MarkerOptions): string {
  return (
    `${XML_DECL}<we:webextension xmlns:we="${NS_WE}" id="{${randomUUID().toUpperCase()}}">` +
    `<we:reference id="${opts.addinId}" version="${officeVersion(opts.version)}" store="developer" storeType="Registry"/>` +
    `<we:alternateReferences/><we:properties>${AUTO_SHOW_PROPERTY}</we:properties><we:bindings/>` +
    `<we:snapshot xmlns:r="${NS_R}"/></we:webextension>`
  );
}

/** Word opens the panel only for a reference to the add-in version it has installed. */
function withVersion(xml: string, version: string): string {
  const tag = /<we:reference\b[^>]*>/.exec(xml)?.[0];
  if (!tag || attr(tag, "version") === version) return xml;
  const fixed = attr(tag, "version") !== undefined
    ? tag.replace(/\sversion="[^"]*"/, ` version="${version}"`)
    : tag.replace("<we:reference", `<we:reference version="${version}"`);
  return xml.replace(tag, fixed);
}

function withAutoShow(xml: string): string {
  const existing = new RegExp(`<we:property\\b[^>]*name="${AUTO_SHOW}"[^>]*/>`).exec(xml)?.[0];
  if (existing) return xml.replace(existing, AUTO_SHOW_PROPERTY);
  if (xml.includes("<we:properties/>")) return xml.replace("<we:properties/>", `<we:properties>${AUTO_SHOW_PROPERTY}</we:properties>`);
  if (xml.includes("</we:properties>")) return xml.replace("</we:properties>", `${AUTO_SHOW_PROPERTY}</we:properties>`);
  const props = `<we:properties>${AUTO_SHOW_PROPERTY}</we:properties>`;
  return xml.includes("<we:bindings") ? xml.replace("<we:bindings", `${props}<we:bindings`) : xml.replace("</we:webextension>", `${props}</we:webextension>`);
}

function emptyTaskpanes(): string {
  return `${XML_DECL}<wetp:taskpanes xmlns:wetp="${NS_WETP}"></wetp:taskpanes>`;
}

/** Makes the pane that references `relId` visible, adding it when there is none. */
function withVisiblePane(xml: string, relId: string): string {
  const doc = /<wetp:taskpanes\b[^>]*\/>/.test(xml)
    ? xml.replace(/<wetp:taskpanes\b([^>]*)\/>/, "<wetp:taskpanes$1></wetp:taskpanes>")
    : xml;
  const panes = [...doc.matchAll(/<wetp:taskpane\b[^>]*>[\s\S]*?<\/wetp:taskpane>/g)].map((m) => m[0]);
  const ours = panes.find((p) => p.includes(`r:id="${relId}"`));
  if (ours) {
    const open = /<wetp:taskpane\b[^>]*>/.exec(ours)![0];
    const visible = /\svisibility="[^"]*"/.test(open)
      ? open.replace(/\svisibility="[^"]*"/, ' visibility="1"')
      : open.replace("<wetp:taskpane", '<wetp:taskpane visibility="1"');
    return doc.replace(ours, ours.replace(open, visible));
  }
  const pane =
    `<wetp:taskpane dockstate="right" visibility="1" width="350" row="${panes.length}">` +
    `<wetp:webextensionref xmlns:r="${NS_R}" r:id="${relId}"/></wetp:taskpane>`;
  return doc.replace("</wetp:taskpanes>", `${pane}</wetp:taskpanes>`);
}
