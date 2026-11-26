import { describe, expect, it } from "vitest";
import { decodeMetadata, encodeMetadata, METADATA_NS } from "../src/word/metadata-xml.js";

describe("metadata XML", () => {
  it("round-trips values with XML-special characters and nested JSON", () => {
    const map = {
      a: 'x ]]> <y> & "z" á',
      writing_style: JSON.stringify({ default: "formal", sections: { "Sección 1": "narrativo" } }),
    };
    expect(decodeMetadata(encodeMetadata(map))).toEqual(map);
  });

  it("round-trips tabs, newlines and carriage returns in values and keys", () => {
    const map = { "line\tkey\n2": "first\nsecond\r\nthird\ttab", plain: "  spaced  " };
    expect(decodeMetadata(encodeMetadata(map))).toEqual(map);
  });

  it("uses the Office Bridge namespace on the root element", () => {
    const doc = new DOMParser().parseFromString(encodeMetadata({ k: "v" }), "application/xml");
    expect(doc.documentElement.namespaceURI).toBe(METADATA_NS);
    expect(doc.documentElement.localName).toBe("metadata");
  });

  it("decodes a part written back with a different prefix", () => {
    const xml = `<ns0:metadata xmlns:ns0="${METADATA_NS}"><ns0:entry key="k">v</ns0:entry></ns0:metadata>`;
    expect(decodeMetadata(xml)).toEqual({ k: "v" });
  });

  it("decodes an empty or foreign document as no metadata", () => {
    expect(decodeMetadata(encodeMetadata({}))).toEqual({});
    expect(decodeMetadata("<other xmlns='urn:x'/>")).toEqual({});
  });
});
