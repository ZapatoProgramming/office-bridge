import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { describe, expect, it } from "vitest";
import { blankPackage, markPackage } from "../src/autoopen/marker.js";

const OPTS = { addinId: "823df7f1-57bb-43f6-a499-0c88ad80c614", version: "0.1.0" };
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

function pkg(files: Record<string, string>): Uint8Array {
  return zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])));
}

function read(bytes: Uint8Array): Record<string, string> {
  return Object.fromEntries(Object.entries(unzipSync(bytes)).map(([k, v]) => [k, strFromU8(v)]));
}

const CONTENT_TYPES =
  `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
  '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
  '<Default Extension="xml" ContentType="application/xml"/>' +
  '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
  '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
  "</Types>";
const ROOT_RELS =
  `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
  "</Relationships>";
const DOCUMENT =
  `${XML}<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Hola</w:t></w:r></w:p></w:body></w:document>`;
const STYLES = `${XML}<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`;

const PLAIN = { "[Content_Types].xml": CONTENT_TYPES, "_rels/.rels": ROOT_RELS, "word/document.xml": DOCUMENT, "word/styles.xml": STYLES };

const WE_CT =
  '<Override PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"/>' +
  '<Override PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"/>';
const WE_ROOT_REL =
  '<Relationship Id="rId2" Type="http://schemas.microsoft.com/office/2011/relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"/>';
const TASKPANES_REL =
  `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
  '<Relationship Id="rId1" Type="http://schemas.microsoft.com/office/2011/relationships/webextension" Target="webextension1.xml"/></Relationships>';
const taskpanes = (visibility: string) =>
  `${XML}<wetp:taskpanes xmlns:wetp="http://schemas.microsoft.com/office/webextensions/taskpanes/2010/11">` +
  `<wetp:taskpane dockstate="right" visibility="${visibility}" width="350" row="0">` +
  '<wetp:webextensionref xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="rId1"/>' +
  "</wetp:taskpane></wetp:taskpanes>";
const webextension = (refId: string) =>
  `${XML}<we:webextension xmlns:we="http://schemas.microsoft.com/office/webextensions/webextension/2010/11" id="{1B54BA44-F874-2F4E-804F-427E648294D5}">` +
  `<we:reference id="${refId}" version="0.1.0.0" store="developer" storeType="Registry"/>` +
  '<we:alternateReferences/><we:properties/><we:bindings/>' +
  '<we:snapshot xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"/></we:webextension>';

/** A package with one task pane already in it, the way Word saves it (spec §3, "Bitacora"). */
function withPane(refId: string, visibility: string): Record<string, string> {
  return {
    ...PLAIN,
    "[Content_Types].xml": CONTENT_TYPES.replace("</Types>", `${WE_CT}</Types>`),
    "_rels/.rels": ROOT_RELS.replace("</Relationships>", `${WE_ROOT_REL}</Relationships>`),
    "word/webextensions/taskpanes.xml": taskpanes(visibility),
    "word/webextensions/_rels/taskpanes.xml.rels": TASKPANES_REL,
    "word/webextensions/webextension1.xml": webextension(refId),
  };
}

const AUTO_SHOW = '<we:property name="Office.AutoShowTaskpaneWithDocument" value="true"/>';

describe("markPackage", () => {
  it("adds every marker part to a package without web extensions", () => {
    const { bytes, changed } = markPackage(blankPackage(), OPTS);
    const out = read(bytes);
    expect(changed).toBe(true);
    expect(out["word/webextensions/webextension1.xml"]).toContain(
      'id="823df7f1-57bb-43f6-a499-0c88ad80c614" version="0.1.0.0" store="developer" storeType="Registry"',
    );
    expect(out["word/webextensions/webextension1.xml"]).toContain(AUTO_SHOW);
    expect(out["word/webextensions/taskpanes.xml"]).toContain('dockstate="right" visibility="1" width="350" row="0"');
    expect(out["word/webextensions/_rels/taskpanes.xml.rels"]).toContain('Target="webextension1.xml"');
    expect(out["_rels/.rels"]).toContain(
      'relationships/webextensiontaskpanes" Target="word/webextensions/taskpanes.xml"',
    );
    expect(out["[Content_Types].xml"]).toContain(
      'PartName="/word/webextensions/taskpanes.xml" ContentType="application/vnd.ms-office.webextensiontaskpanes+xml"',
    );
    expect(out["[Content_Types].xml"]).toContain(
      'PartName="/word/webextensions/webextension1.xml" ContentType="application/vnd.ms-office.webextension+xml"',
    );
  });

  it("gives the root relationship an id that isn't taken", () => {
    const out = read(markPackage(pkg(PLAIN), OPTS).bytes);
    const ids = [...out["_rels/.rels"]!.matchAll(/Id="([^"]+)"/g)].map((m) => m[1]);
    expect(new Set(ids).size).toBe(ids.length);
  });

  it("leaves every other part byte-for-byte equal", () => {
    const before = pkg(PLAIN);
    const after = unzipSync(markPackage(before, OPTS).bytes);
    const original = unzipSync(before);
    expect(after["word/document.xml"]).toEqual(original["word/document.xml"]);
    expect(after["word/styles.xml"]).toEqual(original["word/styles.xml"]);
  });

  it("is idempotent: a marked package reports changed false", () => {
    const once = markPackage(pkg(PLAIN), OPTS);
    const twice = markPackage(once.bytes, OPTS);
    expect(twice.changed).toBe(false);
    expect(read(twice.bytes)).toEqual(read(once.bytes));
  });

  it("upgrades the reference Word writes with visibility 0 and no property", () => {
    const { bytes, changed } = markPackage(pkg(withPane(OPTS.addinId, "0")), OPTS);
    const out = read(bytes);
    expect(changed).toBe(true);
    expect(out["word/webextensions/webextension1.xml"]).toContain(AUTO_SHOW);
    expect(out["word/webextensions/webextension1.xml"]).toContain('id="{1B54BA44-F874-2F4E-804F-427E648294D5}"');
    expect(out["word/webextensions/taskpanes.xml"]).toContain('visibility="1"');
    expect(out["word/webextensions/webextension2.xml"]).toBeUndefined();
    expect(out["word/webextensions/taskpanes.xml"]!.match(/<wetp:taskpane /g)).toHaveLength(1);
  });

  it("points an existing marker at the installed add-in version: Word ignores any other", () => {
    const marked = markPackage(pkg(PLAIN), { ...OPTS, version: "0.3.0" }).bytes;
    expect(read(marked)["word/webextensions/webextension1.xml"]).toContain('version="0.3.0.0"');
    const { bytes, changed } = markPackage(marked, OPTS);
    expect(changed).toBe(true);
    expect(read(bytes)["word/webextensions/webextension1.xml"]).toContain('version="0.1.0.0"');
  });

  it("recognizes our reference whatever the case of the add-in id", () => {
    const out = read(markPackage(pkg(withPane(OPTS.addinId.toUpperCase(), "0")), OPTS).bytes);
    expect(out["word/webextensions/webextension2.xml"]).toBeUndefined();
    expect(out["word/webextensions/webextension1.xml"]).toContain(AUTO_SHOW);
  });

  it("adds ours next to another add-in's task pane without touching it", () => {
    const other = "11111111-2222-3333-4444-555555555555";
    const before = withPane(other, "1");
    const out = read(markPackage(pkg(before), OPTS).bytes);
    expect(out["word/webextensions/webextension1.xml"]).toBe(before["word/webextensions/webextension1.xml"]);
    expect(out["word/webextensions/webextension2.xml"]).toContain(`id="${OPTS.addinId}"`);
    expect(out["word/webextensions/webextension2.xml"]).toContain(AUTO_SHOW);
    expect(out["word/webextensions/taskpanes.xml"]!.match(/<wetp:taskpane /g)).toHaveLength(2);
    expect(out["word/webextensions/taskpanes.xml"]).toContain('r:id="rId1"');
    expect(out["word/webextensions/_rels/taskpanes.xml.rels"]).toContain('Id="rId2"');
    expect(out["word/webextensions/_rels/taskpanes.xml.rels"]).toContain('Target="webextension2.xml"');
    expect(out["[Content_Types].xml"]).toContain('PartName="/word/webextensions/webextension2.xml"');
    expect(out["_rels/.rels"]!.match(/webextensiontaskpanes/g)).toHaveLength(1);
  });

  it("refuses a package that would unpack past the limits, without unpacking it", () => {
    const big = pkg({ ...PLAIN, "word/media/a.bin": "x".repeat(5000) });
    const code = (f: () => unknown) => {
      try {
        f();
        return undefined;
      } catch (e) {
        return (e as { code?: string }).code;
      }
    };
    expect(code(() => markPackage(big, OPTS, { maxEntries: 100, maxTotalBytes: 4000 }))).toBe("INVALID_OP");
    expect(code(() => markPackage(big, OPTS, { maxEntries: 3, maxTotalBytes: 1_000_000 }))).toBe("INVALID_OP");
    expect(markPackage(big, OPTS, { maxEntries: 100, maxTotalBytes: 1_000_000 }).changed).toBe(true);
  });

  it("counts a stored entry by the bytes it really takes, not the size it declares", () => {
    const files = Object.fromEntries(
      Object.entries({ ...PLAIN, "word/media/a.bin": "x".repeat(5000) }).map(([k, v]) => [k, strToU8(v)]),
    );
    const zip = zipSync(files, { level: 0 });
    // Lie in the central directory: the 5000-byte stored entry says it unpacks to 1 byte.
    const name = strToU8("word/media/a.bin");
    const view = new DataView(zip.buffer, zip.byteOffset, zip.byteLength);
    for (let i = 0; i + 46 <= zip.length; i++) {
      if (view.getUint32(i, true) !== 0x02014b50) continue;
      const len = view.getUint16(i + 28, true);
      if (len === name.length && zip.subarray(i + 46, i + 46 + len).every((b, j) => b === name[j])) {
        view.setUint32(i + 24, 1, true);
      }
    }
    let code: string | undefined;
    try {
      markPackage(zip, OPTS, { maxEntries: 100, maxTotalBytes: 4000 });
    } catch (e) {
      code = (e as { code?: string }).code;
    }
    expect(code).toBe("INVALID_OP");
  });

  it("rejects bytes that aren't a .docx package", () => {
    const code = (f: () => unknown) => {
      try {
        f();
        return undefined;
      } catch (e) {
        return (e as { code?: string }).code;
      }
    };
    expect(code(() => markPackage(strToU8("not a zip"), OPTS))).toBe("INVALID_OP");
    expect(code(() => markPackage(pkg({ "a.txt": "x" }), OPTS))).toBe("INVALID_OP");
  });
});

describe("blankPackage", () => {
  it("is a .docx with one empty paragraph and no marker", () => {
    const out = read(blankPackage());
    expect(out["word/document.xml"]).toContain("<w:body><w:p/></w:body>");
    expect(Object.keys(out).some((k) => k.includes("webextension"))).toBe(false);
  });

  it("opens in current Word mode, not Compatibility Mode", () => {
    const out = read(blankPackage());
    expect(out["word/settings.xml"]).toContain(
      '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>',
    );
    expect(out["word/_rels/document.xml.rels"]).toContain(
      'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"',
    );
    expect(out["[Content_Types].xml"]).toContain(
      'PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"',
    );
  });
});
