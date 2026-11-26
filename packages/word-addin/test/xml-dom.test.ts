import { describe, expect, it } from "vitest";
import { descendantsNS, firstDescendantNS } from "../src/word/xml-dom.js";

const A = "urn:test:a";
const B = "urn:test:b";

function parse(xml: string): Document {
  return new DOMParser().parseFromString(xml, "application/xml");
}

describe("descendantsNS", () => {
  it("matches prefixed elements by namespace and local name, in document order", () => {
    const doc = parse(
      `<a:root xmlns:a="${A}" xmlns:b="${B}"><a:p n="1"><a:p n="2"/></a:p><b:p n="x"/><a:q><a:p n="3"/></a:q></a:root>`,
    );
    expect([...descendantsNS(doc, A, "p")].map((e) => e.getAttribute("n"))).toEqual(["1", "2", "3"]);
  });

  it("does not depend on the prefix the XML uses", () => {
    const doc = parse(`<x:root xmlns:x="${A}"><x:p/><p xmlns="${A}"/><y:p xmlns:y="${A}"/></x:root>`);
    expect([...descendantsNS(doc, A, "p")]).toHaveLength(3);
  });

  it("skips elements with the same local name in another namespace", () => {
    const doc = parse(`<root xmlns="${B}"><p/></root>`);
    expect([...descendantsNS(doc, A, "p")]).toHaveLength(0);
  });

  it("does not include the starting element", () => {
    const doc = parse(`<p xmlns="${A}"><p id="inner"/></p>`);
    expect([...descendantsNS(doc.documentElement, A, "p")].map((e) => e.getAttribute("id"))).toEqual(["inner"]);
  });

  it("returns the first match, or undefined", () => {
    const doc = parse(`<root xmlns="${A}"><q/><p id="first"/><p id="second"/></root>`);
    expect(firstDescendantNS(doc, A, "p")?.getAttribute("id")).toBe("first");
    expect(firstDescendantNS(doc, B, "p")).toBeUndefined();
  });
});
