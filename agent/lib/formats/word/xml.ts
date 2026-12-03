/** Small DOM helpers over @xmldom/xmldom for WordprocessingML. */

export const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const W14_NS = "http://schemas.microsoft.com/office/word/2010/wordml";
export const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";

type Xmldom = typeof import("@xmldom/xmldom");
let lib: Xmldom | undefined;

/** Loaded lazily so formats that don't need it keep their bundles small. */
export async function xmldom(): Promise<Xmldom> {
  // In the Electron bundle (esbuild code splitting) import() of this CommonJS package resolves to
  // { default: module.exports } with no named exports, so take the exports from default when present.
  const mod = (await import("@xmldom/xmldom")) as Xmldom & { default?: Xmldom };
  return (lib ??= mod.default ?? mod);
}

export function parseXml(x: Xmldom, text: string): Document {
  const errors: string[] = [];
  const doc = new x.DOMParser({
    errorHandler: { warning: () => {}, error: (m: string) => errors.push(m), fatalError: (m: string) => errors.push(m) },
  }).parseFromString(text, "application/xml");
  if (errors.length || !doc.documentElement) throw new Error(`文档 XML 无法解析：${errors[0] ?? "空文档"}`);
  return doc;
}

export function serialize(x: Xmldom, node: Node): string {
  return new x.XMLSerializer().serializeToString(node);
}

export function elements(parent: Node): Element[] {
  const out: Element[] = [];
  for (let n = parent.firstChild; n; n = n.nextSibling) if (n.nodeType === 1) out.push(n as Element);
  return out;
}

export function isW(el: Node | null | undefined, local?: string): boolean {
  return !!el && el.nodeType === 1 && (el as Element).namespaceURI === W_NS && (local === undefined || (el as Element).localName === local);
}

export function wChild(parent: Element, local: string): Element | undefined {
  return elements(parent).find((e) => isW(e, local));
}

export function wChildren(parent: Element, local: string): Element[] {
  return elements(parent).filter((e) => isW(e, local));
}

export function wAttr(el: Element | undefined, local: string): string | undefined {
  if (!el) return undefined;
  const v = el.getAttributeNS(W_NS, local);
  return v === null || v === "" ? (el.hasAttributeNS(W_NS, local) ? "" : undefined) : v;
}

/** `<w:b/>`, `<w:b w:val="true"/>` -> true; `w:val="0|false|off"` -> false; absent -> undefined. */
export function onOff(el: Element | undefined): boolean | undefined {
  if (!el) return undefined;
  const v = wAttr(el, "val");
  return v === undefined || !["0", "false", "off"].includes(v);
}

export function descendants(root: Element, ns: string, local: string): Element[] {
  return Array.from(root.getElementsByTagNameNS(ns, local) as unknown as ArrayLike<Element>);
}

export function escapeXml(s: string): string {
  return s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
}

/** Characters XML 1.0 can't carry (control chars other than tab/newline). */
export function stripInvalidXmlChars(s: string): string {
  // eslint-disable-next-line no-control-regex
  return s.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F￾￿]/g, "");
}

/** Schema order of `<w:rPr>` children (Word rejects out-of-order properties). */
export const RPR_ORDER = [
  "rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike", "outline", "shadow", "emboss",
  "imprint", "noProof", "snapToGrid", "vanish", "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs",
  "highlight", "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang", "eastAsianLayout",
  "specVanish", "oMath", "rPrChange",
];

/** Schema order of `<w:pPr>` children. */
export const PPR_ORDER = [
  "pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl", "numPr", "suppressLineNumbers",
  "pBdr", "shd", "tabs", "suppressAutoHyphens", "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
  "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind", "contextualSpacing", "mirrorIndents",
  "suppressOverlap", "jc", "textDirection", "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle",
  "rPr", "sectPr", "pPrChange",
];

/**
 * Replace (or remove, with `el === null`) the `w:<local>` child of a properties element,
 * inserting it at its schema position.
 */
export function setOrdered(parent: Element, local: string, el: Element | null, order: string[]) {
  for (const old of wChildren(parent, local)) parent.removeChild(old);
  if (!el) return;
  const rank = order.indexOf(local);
  // Extension properties (`w14:*`) come after every `w:` one.
  const before = elements(parent).find((c) => !isW(c) || order.indexOf(c.localName) > rank);
  parent.insertBefore(el, before ?? null);
}

export function wEl(doc: Document, local: string, attrs: Record<string, string> = {}): Element {
  const el = doc.createElementNS(W_NS, `w:${local}`);
  for (const [k, v] of Object.entries(attrs)) el.setAttributeNS(W_NS, `w:${k}`, v);
  return el;
}
