/**
 * Elements under `root` (not `root` itself) in namespace `ns` with local name `localName`, in
 * document order, whatever prefix the XML gives them.
 *
 * This is what getElementsByTagNameNS does in browsers. We walk the tree ourselves because some DOM
 * implementations (happy-dom, used by the tests) compare the prefixed name there, so `w:p` never
 * matches "p".
 */
export function* descendantsNS(root: Node, ns: string, localName: string): Generator<Element> {
  for (let c = firstElement(root); c; c = c.nextElementSibling) {
    if (c.namespaceURI === ns && c.localName === localName) yield c;
    yield* descendantsNS(c, ns, localName);
  }
}

export function firstDescendantNS(root: Node, ns: string, localName: string): Element | undefined {
  for (const el of descendantsNS(root, ns, localName)) return el;
  return undefined;
}

function firstElement(node: Node): Element | null {
  return "firstElementChild" in node ? (node as ParentNode).firstElementChild : null;
}
