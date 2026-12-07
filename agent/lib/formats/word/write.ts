import { writeFile } from "node:fs/promises";
import type { Block, Marks, Para, Role, Run, TableBlock, TableCell, TableRow, TextRun, WordDoc } from "./model";
import { isInline, isMarker } from "./model";
import { ALIGN, openDocx } from "./read";
import { builtinStyleXml } from "./template";
import {
  descendants,
  elements,
  isW,
  parseXml,
  PKG_REL_NS,
  PPR_ORDER,
  R_NS,
  RPR_ORDER,
  serialize,
  setOrdered,
  stripInvalidXmlChars,
  W14_NS,
  W_NS,
  wAttr,
  wChild,
  wChildren,
  wEl,
  xmldom,
} from "./xml";

type Xmldom = Awaited<ReturnType<typeof xmldom>>;

const HIGHLIGHTS = new Set([
  "black", "blue", "cyan", "green", "magenta", "red", "yellow", "white", "darkBlue", "darkCyan", "darkGreen",
  "darkMagenta", "darkRed", "darkYellow", "darkGray", "lightGray",
]);

const same = (a: unknown, b: unknown) => a === b || JSON.stringify(a) === JSON.stringify(b);

/**
 * Write `final` as a .docx based on `base`: body elements of blocks that didn't change are
 * moved over untouched; changed and new blocks are generated, keeping the original paragraph
 * and run properties. Every other part of the package (headers, footers, images, comments,
 * settings…) is copied as is; styles.xml and numbering.xml only ever gain definitions.
 */
export async function writeDocx(opts: { base: string | Buffer; initial: WordDoc; final: Block[]; outPath?: string }): Promise<Buffer> {
  const x = await xmldom();
  const pkg = await openDocx(opts.base);
  const dom = parseXml(x, pkg.documentXml);
  const body = dom.getElementsByTagNameNS(W_NS, "body")[0] as Element | undefined;
  if (!body) throw new Error("Word 文档没有正文。");
  const original = elements(body);
  const sectPr = original.at(-1) && isW(original.at(-1), "sectPr") ? original.at(-1)! : undefined;
  const init = new Map<number, Block>();
  for (const b of opts.initial.blocks) if (b.o !== undefined) init.set(b.o, b);

  const w = new Writer(x, dom, pkg, opts.initial);
  await w.loadParts();
  w.planLists(opts.final);

  for (const el of original) body.removeChild(el);
  for (const b of opts.final) {
    const orig = b.o !== undefined ? original[b.o] : undefined;
    const before = b.o !== undefined ? init.get(b.o) : undefined;
    if (orig && (b.type === "opaque" || same(b, before))) body.appendChild(orig);
    else if (b.type === "p") body.appendChild(w.para(b, orig));
    else if (b.type === "table") body.appendChild(w.table(b, orig, before?.type === "table" ? before : undefined));
  }
  // Word expects the body to end in a paragraph.
  if (opts.final.length === 0 || opts.final.at(-1)!.type === "table") body.appendChild(wEl(dom, "p"));
  if (sectPr) body.appendChild(sectPr);

  dropStaleTextFills(body);
  pkg.zip.file("word/document.xml", serialize(x, dom));
  await w.saveParts();
  const buf = await pkg.zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
  if (opts.outPath) await writeFile(opts.outPath, buf);
  return buf;
}

/** Schema order of `<w:tcPr>` children. */
/**
 * A theme-color `w14:textFill` beside a plain `w:color` is left over from a color set without it (by
 * earlier versions of this writer, or an editor that doesn't know w14): Word and WPS would paint the
 * old theme color. Whoever writes a theme fill also names the theme color on `w:color`.
 */
function dropStaleTextFills(body: Element) {
  for (const rPr of descendants(body, W_NS, "rPr")) {
    const color = wChild(rPr, "color");
    if (!color || color.hasAttributeNS(W_NS, "themeColor")) continue;
    for (const c of elements(rPr))
      if (c.namespaceURI === W14_NS && c.localName === "textFill" && descendants(c, W14_NS, "schemeClr").length) rPr.removeChild(c);
  }
}

/**
 * The formatting a draft gave to all of a paragraph's text: every text run now has the same value, and
 * at least one was changed to it. Underline, strike-through and highlight stay off the mark (they would
 * show on a list number).
 */
function wholeParaMarks(p: Para): Marks | undefined {
  const runs = p.runs.filter((r): r is TextRun => !isInline(r) && !isMarker(r) && r.t !== "");
  if (!runs.length) return undefined;
  const out: Record<string, unknown> = {};
  for (const k of ["bold", "italic", "color", "size", "font"] as const) {
    const changed = runs.find((r) => r.set?.[k] !== undefined);
    if (changed && runs.every((r) => same(r.m[k] || undefined, changed.m[k] || undefined))) out[k] = changed.set![k];
  }
  return Object.keys(out).length ? (out as Marks) : undefined;
}

const TRPR_ORDER = [
  "cnfStyle", "divId", "gridBefore", "gridAfter", "wBefore", "wAfter", "cantSplit", "trHeight", "tblHeader", "tblCellSpacing", "jc", "hidden",
  "ins", "del", "trPrChange",
];

const TCPR_ORDER = [
  "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap", "tcMar", "textDirection", "tcFitText",
  "vAlign", "hideMark", "headers", "cellIns", "cellDel", "cellMerge", "tcPrChange",
];

class Writer {
  private nsDecl: string;
  private styles?: Document;
  private numbering?: Document;
  private stylesChanged = false;
  private numberingChanged = false;
  private roleStyle = new Map<Role, string>();
  /** Paragraph styles of this output (the parsed document's, plus any added here; the parse itself is shared and must not change). */
  private styleMap: WordDoc["styles"];
  private listNum = new Map<Para, string>();
  /** Relationship ids of document.xml (those of the file, then those added here). */
  private relIds = new Set<string>();
  /** Hyperlinks the draft made: address -> the relationship id given to it, to add on save. */
  private newLinks = new Map<string, string>();

  constructor(
    private x: Xmldom,
    private dom: Document,
    private pkg: Awaited<ReturnType<typeof openDocx>>,
    private initial: WordDoc,
  ) {
    this.styleMap = { ...initial.styles };
    const root = dom.documentElement;
    this.nsDecl = Array.from(root.attributes as unknown as ArrayLike<Attr>)
      .filter((a) => a.name.startsWith("xmlns"))
      .map((a) => `${a.name}="${a.value.replace(/"/g, "&quot;")}"`)
      .join(" ");
    if (!/xmlns:w=/.test(this.nsDecl)) this.nsDecl += ` xmlns:w="${W_NS}"`;
  }

  async loadParts() {
    const s = await this.pkg.zip.file("word/styles.xml")?.async("string");
    if (s) this.styles = parseXml(this.x, s);
    const n = await this.pkg.zip.file("word/numbering.xml")?.async("string");
    if (n) this.numbering = parseXml(this.x, n);
    const r = await this.pkg.zip.file("word/_rels/document.xml.rels")?.async("string");
    if (r) for (const rel of Array.from(parseXml(this.x, r).getElementsByTagName("Relationship") as unknown as ArrayLike<Element>)) this.relIds.add(rel.getAttribute("Id") ?? "");
  }

  /** The relationship id of a hyperlink to `url` the draft made (added to the package on save). */
  private linkRel(url: string): string {
    let id = this.newLinks.get(url);
    if (id) return id;
    let n = this.relIds.size + 1;
    while (this.relIds.has(`rId${n}`)) n++;
    id = `rId${n}`;
    this.relIds.add(id);
    this.newLinks.set(url, id);
    return id;
  }

  async saveParts() {
    // Hyperlinks first: a part added below takes the next free relationship id after them.
    if (this.newLinks.size) {
      const relsPath = "word/_rels/document.xml.rels";
      const rels = parseXml(this.x, (await this.pkg.zip.file(relsPath)?.async("string")) ?? `<Relationships xmlns="${PKG_REL_NS}"/>`);
      for (const [url, id] of this.newLinks) {
        const rel = rels.createElementNS(PKG_REL_NS, "Relationship");
        rel.setAttribute("Id", id);
        rel.setAttribute("Type", `${R_NS}/hyperlink`);
        rel.setAttribute("Target", url);
        rel.setAttribute("TargetMode", "External");
        rels.documentElement.appendChild(rel);
      }
      this.pkg.zip.file(relsPath, serialize(this.x, rels));
    }
    if (this.stylesChanged && this.styles) {
      if (!this.pkg.zip.file("word/styles.xml"))
        await this.addPart("word/styles.xml", "styles", "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml");
      this.pkg.zip.file("word/styles.xml", serialize(this.x, this.styles));
    }
    if (this.numberingChanged && this.numbering) {
      if (!this.pkg.zip.file("word/numbering.xml"))
        await this.addPart("word/numbering.xml", "numbering", "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml");
      this.pkg.zip.file("word/numbering.xml", serialize(this.x, this.numbering));
    }
  }

  /** Register a new part: relationship from document.xml and a content-type override. */
  private async addPart(partPath: string, relType: string, contentType: string) {
    const relsPath = "word/_rels/document.xml.rels";
    const rels = parseXml(
      this.x,
      (await this.pkg.zip.file(relsPath)?.async("string")) ?? `<Relationships xmlns="${PKG_REL_NS}"/>`,
    );
    const ids = new Set(Array.from(rels.getElementsByTagName("Relationship") as unknown as ArrayLike<Element>).map((r) => r.getAttribute("Id")));
    let n = ids.size + 1;
    while (ids.has(`rId${n}`)) n++;
    const rel = rels.createElementNS(PKG_REL_NS, "Relationship");
    rel.setAttribute("Id", `rId${n}`);
    rel.setAttribute("Type", `http://schemas.openxmlformats.org/officeDocument/2006/relationships/${relType}`);
    rel.setAttribute("Target", partPath.replace(/^word\//, ""));
    rels.documentElement.appendChild(rel);
    this.pkg.zip.file(relsPath, serialize(this.x, rels));

    const ctPath = "[Content_Types].xml";
    const ct = parseXml(this.x, (await this.pkg.zip.file(ctPath)?.async("string")) ?? "");
    const o = ct.createElementNS(ct.documentElement.namespaceURI, "Override");
    o.setAttribute("PartName", `/${partPath}`);
    o.setAttribute("ContentType", contentType);
    ct.documentElement.appendChild(o);
    this.pkg.zip.file(ctPath, serialize(this.x, ct));
  }

  /** Parse XML written with the document's prefixes into nodes owned by the document. */
  private frag(xml: string): Node[] {
    const wrap = parseXml(this.x, `<w:wrap ${this.nsDecl}>${xml}</w:wrap>`).documentElement;
    // Serialized fragments re-declare prefixes the document root already declares: drop those.
    const root = this.dom.documentElement;
    const strip = (el: Element) => {
      for (const a of Array.from(el.attributes as unknown as ArrayLike<Attr>))
        if (a.name.startsWith("xmlns:") && root.getAttribute(a.name) === a.value) el.removeAttribute(a.name);
      for (const c of elements(el)) strip(c);
    };
    const out: Node[] = [];
    for (let n = wrap.firstChild; n; n = n.nextSibling) {
      if (n.nodeType === 1) strip(n as Element);
      out.push(this.dom.importNode(n, true));
    }
    return out;
  }

  private fragEl(xml: string): Element {
    return this.frag(xml).find((n) => n.nodeType === 1) as Element;
  }

  // ---- styles & numbering ----

  private styleIdFor(role: Role): string | undefined {
    if (role === "p") return undefined;
    const hit = this.roleStyle.get(role);
    if (hit) return hit;
    const canonical = role === "title" ? "title" : role === "quote" ? "quote" : `heading ${role.slice(1)}`;
    const candidates = Object.entries(this.styleMap).filter(([, s]) => s.role === role);
    const found = candidates.find(([, s]) => s.name.toLowerCase() === canonical) ?? candidates[0];
    let id = found?.[0];
    if (!id) id = this.addRoleStyle(role);
    this.roleStyle.set(role, id);
    return id;
  }

  private addRoleStyle(role: Role): string {
    if (!this.styles) {
      this.styles = parseXml(this.x, `<w:styles xmlns:w="${W_NS}"/>`);
    }
    const root = this.styles.documentElement;
    const all = wChildren(root, "style");
    const taken = new Set(all.map((s) => wAttr(s, "styleId")));
    const base = role === "title" ? "Title" : role === "quote" ? "Quote" : `Heading${role.slice(1)}`;
    let id = base;
    for (let i = 2; taken.has(id); i++) id = `${base}${i}`;
    const normal = all.find((s) => wAttr(s, "type") === "paragraph" && wAttr(s, "default") === "1");
    const kind = role === "title" || role === "quote" ? role : (role as `h${number}`);
    const wrap = parseXml(this.x, `<w:wrap xmlns:w="${W_NS}">${builtinStyleXml(kind, id, normal ? wAttr(normal, "styleId") : undefined)}</w:wrap>`);
    root.appendChild(this.styles.importNode(wrap.documentElement.firstChild!, true));
    this.stylesChanged = true;
    this.styleMap[id] = { name: base, role };
    return id;
  }

  /** Lists created by the draft get numbering definitions: one per numbered list, one shared for bullets. */
  planLists(blocks: Block[]) {
    let group: Para[] = [];
    let bullets: Para[] = [];
    const groups: Para[][] = [];
    const flush = () => {
      if (group.length) groups.push(group);
      group = [];
    };
    const visit = (p: Para) => {
      if (!p.list || p.list.numId) return flush();
      if (!p.list.ordered) {
        bullets.push(p);
        return flush();
      }
      group.push(p);
    };
    for (const b of blocks) {
      if (b.type === "p") visit(b);
      else {
        flush();
        if (b.type === "table") for (const r of b.rows) for (const c of r.cells) for (const p of c.paras) visit(p);
      }
    }
    flush();
    if (!groups.length && !bullets.length) return;
    if (!this.numbering) this.numbering = parseXml(this.x, `<w:numbering ${this.nsDecl}/>`);
    const root = this.numbering.documentElement;
    const absIds = wChildren(root, "abstractNum").map((a) => Number(wAttr(a, "abstractNumId") ?? 0));
    const numIds = wChildren(root, "num").map((n) => Number(wAttr(n, "numId") ?? 0));
    let nextAbs = Math.max(-1, ...absIds) + 1;
    let nextNum = Math.max(0, ...numIds) + 1;
    const firstNum = wChildren(root, "num")[0] ?? wChild(root, "numIdMacAtCleanup") ?? null;
    const addAbstract = (ordered: boolean) => {
      const id = nextAbs++;
      const lvls = Array.from({ length: 9 }, (_, l) => {
        const fmt = ordered ? ["decimal", "lowerLetter", "lowerRoman"][l % 3]! : "bullet";
        const text = ordered ? `%${l + 1}.` : ["•", "◦", "▪"][l % 3]!;
        const font = ordered ? "" : `<w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:hint="default"/></w:rPr>`;
        return `<w:lvl w:ilvl="${l}"><w:start w:val="1"/><w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="${420 * (l + 1)}" w:hanging="420"/></w:pPr>${font}</w:lvl>`;
      }).join("");
      const el = this.numbering!.importNode(
        parseXml(this.x, `<w:wrap xmlns:w="${W_NS}"><w:abstractNum w:abstractNumId="${id}"><w:multiLevelType w:val="hybridMultilevel"/>${lvls}</w:abstractNum></w:wrap>`).documentElement.firstChild!,
        true,
      );
      root.insertBefore(el, firstNum);
      return id;
    };
    const addNum = (abs: number, restart: boolean) => {
      const id = String(nextNum++);
      const override = restart ? `<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>` : "";
      const el = this.numbering!.importNode(
        parseXml(this.x, `<w:wrap xmlns:w="${W_NS}"><w:num w:numId="${id}"><w:abstractNumId w:val="${abs}"/>${override}</w:num></w:wrap>`).documentElement.firstChild!,
        true,
      );
      root.insertBefore(el, wChild(root, "numIdMacAtCleanup") ?? null);
      return id;
    };
    if (bullets.length) {
      const num = addNum(addAbstract(false), false);
      for (const p of bullets) this.listNum.set(p, num);
    }
    if (groups.length) {
      const abs = addAbstract(true);
      for (const g of groups) {
        const num = addNum(abs, true);
        for (const p of g) this.listNum.set(p, num);
      }
    }
    this.numberingChanged = true;
  }

  // ---- blocks ----

  para(p: Para, orig?: Element): Element {
    const el = orig ? (orig.cloneNode(false) as Element) : wEl(this.dom, "p");
    let pPr = p.pPr ? this.fragEl(p.pPr) : undefined;
    if (p.propsChanged || p.o === undefined) pPr = this.patchPPr(p, pPr);
    // The mark's formatting a manual edit chose for an empty paragraph (text typed into it in Word takes it too).
    if (p.mark && (p.propsChanged || p.o === undefined)) {
      pPr ??= wEl(this.dom, "pPr");
      let rPr = p.mark.rPr ? this.fragEl(p.mark.rPr) : wEl(this.dom, "rPr");
      if (p.mark.set) rPr = this.patchRPr(rPr, p.mark.set);
      setOrdered(pPr, "rPr", elements(rPr).length ? rPr : null, PPR_ORDER);
    }
    // Formatting given to all of a paragraph's text goes to its mark too, as when Word formats a whole
    // paragraph: the mark is what colors and sizes the paragraph's bullet or number.
    const whole = p.mark ? undefined : wholeParaMarks(p);
    if (whole) {
      pPr ??= wEl(this.dom, "pPr");
      const rPr = this.patchRPr(wChild(pPr, "rPr") ?? wEl(this.dom, "rPr"), whole);
      setOrdered(pPr, "rPr", elements(rPr).length ? rPr : null, PPR_ORDER);
    }
    if (pPr && elements(pPr).length) el.appendChild(pPr);
    let link: string | undefined;
    let target: Element = el;
    for (const r of p.runs) {
      if (r.link !== link) {
        link = r.link;
        target = el;
        if (link) {
          const h = wEl(this.dom, "hyperlink");
          for (const [name, value] of JSON.parse(link) as [string, string][]) {
            // A link the draft made: to a web address, through a relationship of its own.
            if (name === "@url") {
              h.setAttributeNS(R_NS, "r:id", this.linkRel(value));
              h.setAttributeNS(W_NS, "w:history", "1");
            } else h.setAttribute(name, value);
          }
          el.appendChild(h);
          target = h;
        }
      }
      for (const n of this.run(r)) target.appendChild(n);
    }
    return el;
  }

  private patchPPr(p: Para, pPr: Element | undefined): Element {
    pPr ??= wEl(this.dom, "pPr");
    const cur = wAttr(wChild(pPr, "pStyle"), "val");
    const styleRole = cur ? this.styleMap[cur]?.role : undefined;
    // Same rule as the reader: the style's role, else a heading from the paragraph's outline level.
    const outline = Number(wAttr(wChild(pPr, "outlineLvl"), "val") ?? 9);
    const curRole: Role = styleRole ?? (outline < 6 ? (`h${outline + 1}` as Role) : "p");
    if (curRole !== p.role) {
      if (p.role !== "p") setOrdered(pPr, "pStyle", wEl(this.dom, "pStyle", { val: this.styleIdFor(p.role)! }), PPR_ORDER);
      // Back to body text: drop a heading/title/quote style, keep a custom body style.
      else if (styleRole) setOrdered(pPr, "pStyle", null, PPR_ORDER);
      setOrdered(pPr, "outlineLvl", null, PPR_ORDER);
    }
    const numId = p.list?.numId ?? this.listNum.get(p);
    if (p.list?.fromStyle) {
      // Its style numbers it: nothing of its own.
      setOrdered(pPr, "numPr", null, PPR_ORDER);
    } else if (p.list && numId) {
      const numPr = wEl(this.dom, "numPr");
      numPr.appendChild(wEl(this.dom, "ilvl", { val: String(p.list.level) }));
      numPr.appendChild(wEl(this.dom, "numId", { val: numId }));
      setOrdered(pPr, "numPr", numPr, PPR_ORDER);
    } else if (!p.list) {
      const style = wAttr(wChild(pPr, "pStyle"), "val");
      // A style that numbers its paragraphs is switched off with numId 0, when the paragraph kept its role
      // (its numbering was taken off). Given that role now (a new heading, h1 made h2), the style numbers it.
      if (style && this.initial.styleLists?.includes(style) && curRole === p.role) {
        const off = wEl(this.dom, "numPr");
        off.appendChild(wEl(this.dom, "numId", { val: "0" }));
        setOrdered(pPr, "numPr", off, PPR_ORDER);
      } else setOrdered(pPr, "numPr", null, PPR_ORDER);
    }
    // The reader leaves left/start alignment unset and reads distribute as justify: only write jc
    // when the alignment actually differs from the paragraph's own, so an explicit left or distribute stays.
    const curJc = wAttr(wChild(pPr, "jc"), "val");
    if (p.align && p.align !== (curJc ? ALIGN[curJc] : undefined)) {
      const jc = { left: "left", center: "center", right: "right", justify: "both" } as const;
      setOrdered(pPr, "jc", wEl(this.dom, "jc", { val: jc[p.align] }), PPR_ORDER);
    }
    return pPr;
  }

  private run(r: Run): Node[] {
    if (isInline(r)) return this.frag(r.xml);
    if (isMarker(r)) return this.frag(r.marker);
    return [this.textRun(r)];
  }

  private textRun(r: TextRun): Element {
    const el = wEl(this.dom, "r");
    let rPr = r.rPr ? this.fragEl(r.rPr) : undefined;
    if (r.set) rPr = this.patchRPr(rPr ?? wEl(this.dom, "rPr"), r.set);
    if (rPr && elements(rPr).length) el.appendChild(rPr);
    const text = stripInvalidXmlChars(r.t);
    let buf = "";
    const flush = () => {
      if (!buf) return;
      const t = wEl(this.dom, "t");
      t.setAttributeNS("http://www.w3.org/XML/1998/namespace", "xml:space", "preserve");
      t.appendChild(this.dom.createTextNode(buf));
      el.appendChild(t);
      buf = "";
    };
    for (const ch of text) {
      if (ch === "\t" || ch === "\n") {
        flush();
        el.appendChild(wEl(this.dom, ch === "\t" ? "tab" : "br"));
      } else buf += ch;
    }
    flush();
    return el;
  }

  private patchRPr(rPr: Element, set: Marks): Element {
    const d = this.dom;
    const flag = (local: string, v: boolean | undefined) => {
      if (v === undefined) return;
      setOrdered(rPr, local, v ? wEl(d, local) : wEl(d, local, { val: "0" }), RPR_ORDER);
    };
    flag("b", set.bold);
    if (set.bold !== undefined) flag("bCs", set.bold);
    flag("i", set.italic);
    if (set.italic !== undefined) flag("iCs", set.italic);
    flag("strike", set.strike);
    // A double strike-through is not ours to set, and would stay on text whose strike-through was taken off.
    if (set.strike !== undefined) setOrdered(rPr, "dstrike", null, RPR_ORDER);
    if (set.underline !== undefined) setOrdered(rPr, "u", wEl(d, "u", { val: set.underline ? "single" : "none" }), RPR_ORDER);
    if (set.color !== undefined) {
      setOrdered(rPr, "color", set.color ? wEl(d, "color", { val: set.color.replace(/^#/, "").toUpperCase() }) : null, RPR_ORDER);
      // Word 2010+/WPS paint the text with `w14:textFill` when it is there, over `w:color`: the old fill would win.
      for (const c of elements(rPr)) if (c.namespaceURI === W14_NS && c.localName === "textFill") rPr.removeChild(c);
    }
    if (set.highlight !== undefined) {
      const hl = set.highlight.replace(/^#/, "");
      const named = [...HIGHLIGHTS].find((h) => h.toLowerCase() === hl.toLowerCase());
      setOrdered(rPr, "highlight", hl && named ? wEl(d, "highlight", { val: named }) : null, RPR_ORDER);
      setOrdered(rPr, "shd", hl && !named ? wEl(d, "shd", { val: "clear", color: "auto", fill: hl.toUpperCase() }) : null, RPR_ORDER);
    }
    if (set.size !== undefined) {
      const v = set.size ? String(Math.round(set.size * 2)) : null;
      setOrdered(rPr, "sz", v ? wEl(d, "sz", { val: v }) : null, RPR_ORDER);
      setOrdered(rPr, "szCs", v ? wEl(d, "szCs", { val: v }) : null, RPR_ORDER);
    }
    if (set.font !== undefined)
      setOrdered(rPr, "rFonts", set.font ? wEl(d, "rFonts", { ascii: set.font, hAnsi: set.font, eastAsia: set.font, cs: set.font }) : null, RPR_ORDER);
    return rPr;
  }

  table(t: TableBlock, orig: Element | undefined, before: TableBlock | undefined): Element {
    const origRows = orig ? wChildren(orig, "tr") : [];
    const el = orig ? (orig.cloneNode(false) as Element) : wEl(this.dom, "tbl");
    if (orig) {
      for (const c of elements(orig)) if (!isW(c, "tr")) el.appendChild(c.cloneNode(true));
    } else {
      el.appendChild(this.newTblPr());
      const cols = Math.max(1, ...t.rows.map((r) => r.cells.length));
      const grid = wEl(this.dom, "tblGrid");
      for (let i = 0; i < cols; i++) grid.appendChild(wEl(this.dom, "gridCol", { w: String(Math.floor(8306 / cols)) }));
      el.appendChild(grid);
    }
    for (const row of t.rows) {
      const o = row.o !== undefined ? origRows[row.o] : undefined;
      const prev = row.o !== undefined ? before?.rows[row.o] : undefined;
      if (o && same(row, prev)) el.appendChild(o.cloneNode(true));
      // New rows copy the properties of the row the engine took as their template.
      else el.appendChild(this.row(row, o ?? origRows[row.tpl ?? -1] ?? origRows.at(-1), o ? prev : undefined, !o));
    }
    if (orig && t.grid) this.regrid(el, t.grid);
    return el;
  }

  /**
   * Columns were inserted or deleted: tblGrid gets the columns of `grid` (a new one as wide as its
   * neighbour), scaled to the table's former width, and each cell the width of the columns it spans.
   */
  private regrid(tbl: Element, grid: (number | null)[]) {
    const old = wChild(tbl, "tblGrid");
    const olds = old ? wChildren(old, "gridCol").map((c) => Number(wAttr(c, "w")) || 0) : [];
    const total = olds.reduce((a, b) => a + b, 0) || 8306;
    let widths = grid.map((k) => (k !== null ? olds[k] : undefined));
    widths = widths.map((w, i) => w ?? widths.slice(0, i).reverse().find((x) => x !== undefined) ?? widths.slice(i + 1).find((x) => x !== undefined) ?? total / grid.length);
    const sum = widths.reduce((a, b) => a! + b!, 0) || 1;
    const cols = widths.map((w) => Math.max(1, Math.round((w! * total) / sum)));
    const next = wEl(this.dom, "tblGrid");
    for (const w of cols) next.appendChild(wEl(this.dom, "gridCol", { w: String(w) }));
    if (old) tbl.replaceChild(next, old);
    else tbl.insertBefore(next, wChildren(tbl, "tr")[0] ?? null);
    for (const tr of wChildren(tbl, "tr")) {
      const trPr = wChild(tr, "trPr");
      let g = Number((trPr && wAttr(wChild(trPr, "gridBefore"), "val")) ?? 0);
      for (const tc of wChildren(tr, "tc")) {
        const tcPr = wChild(tc, "tcPr");
        const span = Number((tcPr && wAttr(wChild(tcPr, "gridSpan"), "val")) ?? 1);
        const tcW = tcPr ? wChild(tcPr, "tcW") : undefined;
        // Percent or automatic widths follow the grid by themselves.
        if (tcW && (wAttr(tcW, "type") ?? "dxa") === "dxa") {
          const w = cols.slice(g, g + span).reduce((a, b) => a + b, 0);
          if (w) setOrdered(tcPr!, "tcW", wEl(this.dom, "tcW", { w: String(w), type: "dxa" }), TCPR_ORDER);
        }
        g += span;
      }
    }
  }

  private newTblPr(): Element {
    const tblPr = wEl(this.dom, "tblPr");
    const grid = this.styles
      ? wChildren(this.styles.documentElement, "style").find((s) => wAttr(s, "type") === "table" && /table grid/i.test(wAttr(wChild(s, "name"), "val") ?? ""))
      : undefined;
    if (grid) tblPr.appendChild(wEl(this.dom, "tblStyle", { val: wAttr(grid, "styleId")! }));
    tblPr.appendChild(wEl(this.dom, "tblW", { w: "5000", type: "pct" }));
    if (!grid) {
      const borders = wEl(this.dom, "tblBorders");
      for (const side of ["top", "left", "bottom", "right", "insideH", "insideV"])
        borders.appendChild(wEl(this.dom, side, { val: "single", sz: "4", space: "0", color: "auto" }));
      tblPr.appendChild(borders);
    }
    tblPr.appendChild(wEl(this.dom, "tblLook", { val: "04A0", firstRow: "1", lastRow: "0", firstColumn: "1", lastColumn: "0", noHBand: "0", noVBand: "1" }));
    return tblPr;
  }

  private row(row: TableRow, orig: Element | undefined, before: TableRow | undefined, fresh: boolean): Element {
    const el = orig ? (orig.cloneNode(false) as Element) : wEl(this.dom, "tr");
    if (orig) for (const c of elements(orig)) if (isW(c, "trPr") || isW(c, "tblPrEx")) el.appendChild(c.cloneNode(true));
    // Columns inserted or deleted before the row's first cell.
    if (!fresh && (row.gridBefore ?? 0) !== (before?.gridBefore ?? 0)) {
      let trPr = wChild(el, "trPr");
      if (!trPr) el.insertBefore((trPr = wEl(this.dom, "trPr")), elements(el).find((c) => !isW(c, "tblPrEx")) ?? null);
      setOrdered(trPr, "gridBefore", row.gridBefore ? wEl(this.dom, "gridBefore", { val: String(row.gridBefore) }) : null, TRPR_ORDER);
    }
    const origCells = orig ? wChildren(orig, "tc") : [];
    // Spans of a template row only fit a new row with the same number of cells.
    const keepSpans = !fresh || origCells.length === row.cells.length;
    row.cells.forEach((cell, i) => {
      const o = fresh ? undefined : cell.o !== undefined ? origCells[cell.o] : undefined;
      const prev = !fresh && cell.o !== undefined ? before?.cells[cell.o] : undefined;
      if (o && same(cell, prev)) el.appendChild(o.cloneNode(true));
      else el.appendChild(this.cell(cell, o ?? origCells[i] ?? origCells.at(-1), o ? prev : undefined, keepSpans));
    });
    return el;
  }

  private cell(cell: TableCell, orig: Element | undefined, before: TableCell | undefined, keepSpans = true): Element {
    const el = orig ? (orig.cloneNode(false) as Element) : wEl(this.dom, "tc");
    const tcPr = orig ? wChild(orig, "tcPr") : undefined;
    let copy: Element | undefined;
    if (tcPr) {
      copy = tcPr.cloneNode(true) as Element;
      // A fresh row built from a template row must not continue its vertical merge.
      if (!before) for (const v of [...wChildren(copy, "vMerge"), ...wChildren(copy, "hMerge")]) copy.removeChild(v);
      if (!keepSpans) for (const v of wChildren(copy, "gridSpan")) copy.removeChild(v);
    }
    // The column span is the model's (columns inserted or deleted inside a merged cell).
    const span = cell.span ?? 1;
    if (span !== Number((copy && wAttr(wChild(copy, "gridSpan"), "val")) ?? 1)) {
      copy ??= wEl(this.dom, "tcPr");
      setOrdered(copy, "gridSpan", span > 1 ? wEl(this.dom, "gridSpan", { val: String(span) }) : null, TCPR_ORDER);
    }
    // The draft moved a vertical merge (deleting or inserting rows inside it).
    if (cell.vMerge !== before?.vMerge) {
      copy ??= wEl(this.dom, "tcPr");
      setOrdered(copy, "vMerge", cell.vMerge ? wEl(this.dom, "vMerge", cell.vMerge === "restart" ? { val: "restart" } : {}) : null, TCPR_ORDER);
    }
    if (copy && (tcPr || elements(copy).length)) el.appendChild(copy);
    // Children other than paragraphs (bookmarks, comment ranges…) stay where they were; each original
    // paragraph is replaced by its paragraph in the model, followed by the new paragraphs after it.
    const content = orig && before ? elements(orig).filter((c) => !isW(c, "tcPr")) : [];
    const origParas = content.filter((c) => isW(c, "p"));
    const lead: Para[] = [];
    const after = new Map<number, Para[]>();
    let cur = lead;
    for (const p of cell.paras) {
      if (p.o !== undefined && origParas[p.o] && !after.has(p.o)) after.set(p.o, (cur = [p]));
      else cur.push(p);
    }
    let paras = 0;
    const emit = (p: Para) => {
      const o = p.o !== undefined && after.get(p.o)?.[0] === p ? origParas[p.o] : undefined;
      const prev = o ? before?.paras[p.o!] : undefined;
      el.appendChild(o && same(p, prev) ? o.cloneNode(true) : this.para(p, o));
      paras++;
    };
    let leadDone = false;
    for (const c of content) {
      if (!isW(c, "p")) {
        el.appendChild(c.cloneNode(true));
        continue;
      }
      if (!leadDone) lead.forEach(emit);
      leadDone = true;
      after.get(origParas.indexOf(c))?.forEach(emit);
    }
    if (!leadDone) lead.forEach(emit);
    if (!paras) el.appendChild(wEl(this.dom, "p"));
    return el;
  }
}
