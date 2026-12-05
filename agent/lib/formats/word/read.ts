import { readFile, stat } from "node:fs/promises";
import path from "node:path";
import type { Align, Block, InlineRun, ListInfo, Marks, Para, Role, Run, StyleInfo, TableBlock, TextRun, WordDoc } from "./model";
import {
  descendants,
  elements,
  isW,
  onOff,
  parseXml,
  R_NS,
  serialize,
  W_NS,
  wAttr,
  wChild,
  wChildren,
  xmldom,
} from "./xml";

type Xmldom = Awaited<ReturnType<typeof xmldom>>;

export type DocxPackage = {
  zip: import("jszip");
  documentXml: string;
  /** document.xml relationship id -> zip path. */
  rels: Record<string, string>;
  /** document.xml relationship id -> address, of external targets (hyperlinks). */
  urls?: Record<string, string>;
};

export async function openDocx(src: string | Buffer): Promise<DocxPackage> {
  const JSZip = (await import("jszip")).default;
  let zip: import("jszip");
  try {
    zip = await JSZip.loadAsync(typeof src === "string" ? await readFile(src) : src);
  } catch {
    throw new Error("无法打开这个 Word 文件（不是有效的 .docx，或文件已损坏）。旧版 .doc 请先在 Word 中另存为 .docx。");
  }
  const main = zip.file("word/document.xml");
  if (!main) throw new Error("这个文件不是 Word 文档（缺少 word/document.xml）。");
  const documentXml = await main.async("string");
  const rels: Record<string, string> = {};
  const urls: Record<string, string> = {};
  const relsXml = await zip.file("word/_rels/document.xml.rels")?.async("string");
  if (relsXml) {
    const x = await xmldom();
    for (const r of Array.from(parseXml(x, relsXml).getElementsByTagName("Relationship") as unknown as ArrayLike<Element>)) {
      const target = r.getAttribute("Target") ?? "";
      if (r.getAttribute("TargetMode") === "External") {
        urls[r.getAttribute("Id") ?? ""] = target;
        continue;
      }
      rels[r.getAttribute("Id") ?? ""] = target.startsWith("/") ? target.slice(1) : path.posix.join("word", target);
    }
  }
  return { zip, documentXml, rels, urls };
}

const cache = new Map<string, { mtimeMs: number; size: number; doc: WordDoc }>();
const KEEP = 4;

/** Parse a .docx into the block model (cached by path + mtime). */
export async function readDocx(filePath: string): Promise<WordDoc> {
  const st = await stat(filePath);
  const hit = cache.get(filePath);
  if (hit && hit.mtimeMs === st.mtimeMs && hit.size === st.size) {
    cache.delete(filePath);
    cache.set(filePath, hit);
    return hit.doc;
  }
  const doc = await parseDocx(await openDocx(filePath));
  cache.set(filePath, { mtimeMs: st.mtimeMs, size: st.size, doc });
  while (cache.size > KEEP) cache.delete(cache.keys().next().value!);
  return doc;
}

export async function parseDocx(pkg: DocxPackage): Promise<WordDoc> {
  const x = await xmldom();
  const stylesXml = await pkg.zip.file("word/styles.xml")?.async("string");
  const numberingXml = await pkg.zip.file("word/numbering.xml")?.async("string");
  const styles = stylesXml ? parseStyles(x, stylesXml) : { styles: {}, styleNum: {} };
  const numbering = numberingXml ? parseNumbering(x, numberingXml) : {};
  const dom = parseXml(x, pkg.documentXml);
  const body = descendants(dom.documentElement, W_NS, "body")[0];
  if (!body) throw new Error("Word 文档没有正文。");
  const ctx: Ctx = { x, rels: pkg.rels, urls: pkg.urls ?? {}, styles: styles.styles, styleNum: styles.styleNum, numbering, n: { image: 0, note: 0, field: 0, object: 0 } };
  const blocks: Block[] = [];
  elements(body).forEach((el, o) => {
    if (isW(el, "sectPr")) return;
    const id = `b${o}`;
    if (isW(el, "p")) blocks.push(parsePara(ctx, el, id, o));
    else if (isW(el, "tbl")) blocks.push(parseTable(ctx, el, id, o));
    else blocks.push(opaque(el, id, o));
  });
  return { blocks, styles: styles.styles, numbering, styleLists: Object.keys(styles.styleNum) };
}

type Ctx = {
  x: Xmldom;
  rels: Record<string, string>;
  urls: Record<string, string>;
  styles: Record<string, StyleInfo>;
  /** styleId -> numId of lists defined by the style. */
  styleNum: Record<string, { numId: string; level: number }>;
  numbering: Record<string, boolean[]>;
  n: { image: number; note: number; field: number; object: number };
  /** A complex field (fldChar begin … end) being collected. */
  /** `shown`: how much of `result` the paragraphs it has spanned so far show (a table of contents' lines). */
  field?: { depth: number; xml: string[]; instr: string; result: string; separated: boolean; shown?: number };
};

function textOf(el: Element): string {
  return descendants(el, W_NS, "t").map((t) => t.textContent ?? "").join("");
}

function opaque(el: Element, id: string, o: number): Block {
  const hidden = ["bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart", "permEnd"].includes(el.localName);
  let label = "内容";
  if (isW(el, "sdt")) {
    const gallery = descendants(el, W_NS, "docPartGallery").map((g) => wAttr(g, "val") ?? "")[0] ?? "";
    label = /table of contents/i.test(gallery) ? "目录" : "内容控件";
  } else if (isW(el, "altChunk")) label = "嵌入内容";
  const paras = descendants(el, W_NS, "p");
  const text = paras.length ? paras.map(textOf).join("\n") : textOf(el);
  return { type: "opaque", id, o, label, text, ...(hidden ? { hidden: true } : {}) };
}

const TABLE_PARTS = new Set(["tblPr", "tblGrid", "tr"]);
const ROW_PARTS = new Set(["trPr", "tblPrEx", "tc"]);

function parseTable(ctx: Ctx, tbl: Element, id: string, o: number): TableBlock {
  // Rows or cells wrapped in content controls / custom XML can't be rewritten faithfully.
  const wrapped =
    elements(tbl).some((e) => !isW(e) || !TABLE_PARTS.has(e.localName)) ||
    wChildren(tbl, "tr").some((tr) => elements(tr).some((e) => !isW(e) || !ROW_PARTS.has(e.localName)));
  return {
    type: "table",
    id,
    o,
    ...(wrapped ? { locked: "表格中有内容控件等特殊结构，只能整体移动或删除" } : {}),
    rows: wChildren(tbl, "tr").map((tr, r) => {
      const trPr = wChild(tr, "trPr");
      const gridBefore = Number((trPr && wAttr(wChild(trPr, "gridBefore"), "val")) ?? 0);
      return {
        o: r,
        ...(gridBefore > 0 ? { gridBefore } : {}),
        cells: wChildren(tr, "tc").map((tc, c) => {
          const nested = wChildren(tc, "tbl").length > 0;
          // Content controls, custom XML… hold paragraphs the model doesn't see: the cell stays as is.
          const special = elements(tc).some((e) => !isW(e) || !CELL_PARTS.has(e.localName));
          const tcPr = wChild(tc, "tcPr");
          const span = Number((tcPr && wAttr(wChild(tcPr, "gridSpan"), "val")) ?? 1);
          const vm = tcPr ? wChild(tcPr, "vMerge") : undefined;
          const paras = wChildren(tc, "p").map((p, k) => parsePara(ctx, p, `${id}.${r}.${c}.${k}`, k));
          // A field that spans paragraphs: rewriting one of them would leave the field without its start or end.
          const field = paras.some((p) => p.locked);
          return {
            o: c,
            paras,
            ...(span > 1 ? { span } : {}),
            ...(vm ? { vMerge: wAttr(vm, "val") === "restart" ? ("restart" as const) : ("continue" as const) } : {}),
            ...(nested ? { locked: "单元格中有嵌套表格" } : special ? { locked: "单元格中有内容控件等特殊结构" } : field ? { locked: "单元格中有跨段落的域（如目录、邮件合并）" } : {}),
          };
        }),
      };
    }),
  };
}

/** Cell children the model handles: paragraphs, plus zero-width marks the writer keeps in place. */
const CELL_PARTS = new Set(["tcPr", "p", "tbl", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "permStart", "permEnd", "proofErr"]);

export const ALIGN: Record<string, Align> = { left: "left", start: "left", center: "center", right: "right", end: "right", both: "justify", distribute: "justify" };

export function parsePara(ctx: Ctx, el: Element, id: string, o?: number): Para {
  const pPr = wChild(el, "pPr");
  const styleId = wAttr(wChild(pPr ?? el, "pStyle"), "val");
  const style = styleId ? ctx.styles[styleId] : undefined;
  let role: Role = style?.role ?? "p";
  const outline = pPr ? wAttr(wChild(pPr, "outlineLvl"), "val") : undefined;
  if (role === "p" && outline !== undefined && Number(outline) < 6) role = `h${Number(outline) + 1}` as Role;
  const para: Para = { type: "p", id, ...(o !== undefined ? { o } : {}), role, runs: [] };
  if (pPr) para.pPr = serialize(ctx.x, pPr);
  const list = listOf(ctx, pPr, styleId);
  if (list) para.list = list;
  const jc = pPr ? wAttr(wChild(pPr, "jc"), "val") : undefined;
  if (jc && ALIGN[jc] && ALIGN[jc] !== "left") para.align = ALIGN[jc];
  const lockedAtStart = !!ctx.field;
  const state = { revisions: false };
  walk(ctx, el, undefined, para.runs, state);
  // A field going on past this paragraph (a table of contents): the paragraph shows its own line of the
  // result. Display only: such paragraphs are locked, written back as they were.
  if (ctx.field) {
    const part = ctx.field.result.slice(ctx.field.shown ?? 0);
    ctx.field.shown = ctx.field.result.length;
    if (part) para.runs.push({ t: part, m: {} });
  }
  mergeTextRuns(para.runs);
  // An empty paragraph: text typed into it takes the formatting of its mark.
  const markRPr = pPr ? wChild(pPr, "rPr") : undefined;
  if (markRPr && !para.runs.some((r) => "t" in r && r.t)) para.mark = { t: "", m: parseMarks(markRPr), rPr: serialize(ctx.x, markRPr) };
  if (state.revisions) para.revisions = true;
  if (lockedAtStart || ctx.field) para.locked = "这段属于跨段落的域（如目录），不能修改";
  return para;
}

function listOf(ctx: Ctx, pPr: Element | undefined, styleId: string | undefined): ListInfo | undefined {
  const numPr = pPr ? wChild(pPr, "numPr") : undefined;
  let numId = numPr ? wAttr(wChild(numPr, "numId"), "val") : undefined;
  let level = Number((numPr && wAttr(wChild(numPr, "ilvl"), "val")) ?? 0);
  let fromStyle = false;
  if (numId === undefined && styleId && ctx.styleNum[styleId]) {
    ({ numId, level } = ctx.styleNum[styleId]);
    fromStyle = true;
  }
  if (numId === undefined || numId === "0") return undefined;
  return { ordered: ctx.numbering[numId]?.[level] ?? false, level, numId, ...(fromStyle ? { fromStyle } : {}) };
}

const MARKERS = new Set(["bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart", "permEnd", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd"]);
const MATH_NS = "http://schemas.openxmlformats.org/officeDocument/2006/math";

function linkKey(el: Element): string {
  return JSON.stringify(Array.from(el.attributes as unknown as ArrayLike<Attr>).map((a) => [a.name, a.value]));
}

function walk(ctx: Ctx, parent: Element, link: string | undefined, out: Run[], state: { revisions: boolean }) {
  for (const el of elements(parent)) {
    if (isW(el, "pPr")) continue;
    if (ctx.field) {
      consumeField(ctx, el, out, link);
      continue;
    }
    if (isW(el, "r")) {
      if (descendants(el, W_NS, "fldChar").length) {
        consumeField(ctx, el, out, link);
        continue;
      }
      runParts(ctx, el, link, out);
    } else if (isW(el, "hyperlink")) walk(ctx, el, linkKey(el), out, state);
    else if (isW(el, "ins") || isW(el, "moveTo")) {
      state.revisions = true;
      walk(ctx, el, link, out, state);
    } else if (isW(el, "del") || isW(el, "moveFrom")) state.revisions = true;
    else if (isW(el, "smartTag") || isW(el, "customXml") || isW(el, "dir") || isW(el, "bdo")) walk(ctx, el, link, out, state);
    else if (isW(el) && MARKERS.has(el.localName)) out.push({ marker: serialize(ctx.x, el), ...(link ? { link } : {}) });
    else if (isW(el, "fldSimple")) {
      const instr = (wAttr(el, "instr") ?? "").trim().split(/\s+/)[0]?.toUpperCase() ?? "";
      out.push(inline(ctx, "field", `⟦域${++ctx.n.field}${instr ? `:${instr}` : ""}⟧`, serialize(ctx.x, el), link, textOf(el)));
    } else if (isW(el, "sdt")) {
      out.push(inline(ctx, "object", `⟦控件${++ctx.n.object}⟧`, serialize(ctx.x, el), link, textOf(el)));
    } else if (el.namespaceURI === MATH_NS) {
      out.push(inline(ctx, "object", `⟦公式${++ctx.n.object}⟧`, serialize(ctx.x, el), link, el.textContent ?? ""));
    } else {
      out.push(inline(ctx, "object", `⟦对象${++ctx.n.object}⟧`, serialize(ctx.x, el), link));
    }
  }
}

function inline(_ctx: Ctx, kind: InlineRun["kind"], label: string, xml: string, link?: string, text?: string, img?: string): InlineRun {
  return { inline: label, kind, xml, ...(text ? { text } : {}), ...(img ? { img } : {}), ...(link ? { link } : {}) };
}

/** Collect everything from fldChar begin to its matching end into one inline object. */
function consumeField(ctx: Ctx, el: Element, out: Run[], link: string | undefined) {
  if (!ctx.field) ctx.field = { depth: 0, xml: [], instr: "", result: "", separated: false };
  const f = ctx.field;
  f.xml.push(serialize(ctx.x, el));
  const visit = (n: Element) => {
    if (isW(n, "fldChar")) {
      const t = wAttr(n, "fldCharType");
      if (t === "begin") f.depth++;
      else if (t === "separate" && f.depth === 1) f.separated = true;
      else if (t === "end") f.depth--;
    } else if (isW(n, "instrText") && f.depth === 1) f.instr += n.textContent ?? "";
    else if (isW(n, "t") && f.separated && f.depth === 1) f.result += n.textContent ?? "";
    for (const c of elements(n)) visit(c);
  };
  visit(el);
  if (f.depth <= 0) {
    ctx.field = undefined;
    const word = f.instr.trim().split(/\s+/)[0]?.toUpperCase() ?? "";
    const xml = f.xml.join("");
    out.push(inline(ctx, "field", `⟦域${++ctx.n.field}${word ? `:${word}` : ""}⟧`, xml, link, f.result.slice(f.shown ?? 0)));
  }
}

function runParts(ctx: Ctx, r: Element, link: string | undefined, out: Run[]) {
  const rPrEl = wChild(r, "rPr");
  const rPr = rPrEl ? serialize(ctx.x, rPrEl) : undefined;
  const m = parseMarks(rPrEl);
  let text = "";
  const flush = () => {
    if (!text) return;
    const run: TextRun = { t: text, m: { ...m } };
    if (rPr) run.rPr = rPr;
    if (link) {
      run.link = link;
      const rid = (JSON.parse(link) as [string, string][]).find(([name]) => name === "r:id")?.[1];
      const href = rid ? ctx.urls[rid] : undefined;
      if (href) run.href = href;
    }
    out.push(run);
    text = "";
  };
  const single = (child: Element) => {
    const clone = r.cloneNode(false) as Element;
    if (rPrEl) clone.appendChild(rPrEl.cloneNode(true));
    clone.appendChild(child.cloneNode(true));
    return serialize(ctx.x, clone);
  };
  const push = (run: Run) => {
    flush();
    out.push(run);
  };
  for (const c of elements(r)) {
    if (!isW(c)) {
      push(inline(ctx, "object", `⟦对象${++ctx.n.object}⟧`, single(c), link));
      continue;
    }
    switch (c.localName) {
      case "rPr":
      case "lastRenderedPageBreak":
      case "softHyphen":
      case "delText":
        break;
      case "t":
        text += c.textContent ?? "";
        break;
      case "tab":
      case "ptab":
        text += "\t";
        break;
      case "cr":
        text += "\n";
        break;
      case "noBreakHyphen":
        text += "‑";
        break;
      case "br": {
        const type = wAttr(c, "type");
        if (type === "page") push(inline(ctx, "break", "⟦分页⟧", single(c), link));
        else if (type === "column") push(inline(ctx, "break", "⟦分栏⟧", single(c), link));
        else text += "\n";
        break;
      }
      case "drawing":
      case "pict":
      case "object": {
        const blip = c.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/main", "blip")[0] as Element | undefined;
        const imageData = descendants(c, "urn:schemas-microsoft-com:vml", "imagedata")[0];
        const rid = blip?.getAttributeNS(R_NS, "embed") || imageData?.getAttributeNS(R_NS, "id") || "";
        push(inline(ctx, "image", `⟦图${++ctx.n.image}⟧`, single(c), link, undefined, ctx.rels[rid]));
        break;
      }
      case "footnoteReference":
        push(inline(ctx, "note", `⟦脚注${++ctx.n.note}⟧`, single(c), link));
        break;
      case "endnoteReference":
        push(inline(ctx, "note", `⟦尾注${++ctx.n.note}⟧`, single(c), link));
        break;
      case "commentReference":
      case "annotationRef":
      case "footnoteRef":
      case "endnoteRef":
      case "separator":
      case "continuationSeparator":
        push({ marker: single(c), ...(link ? { link } : {}) });
        break;
      default:
        push(inline(ctx, "object", `⟦对象${++ctx.n.object}⟧`, single(c), link));
    }
  }
  flush();
}

/** Adjacent text runs with identical formatting become one (Word splits runs for spell-check ids etc.). */
function mergeTextRuns(runs: Run[]) {
  for (let i = runs.length - 1; i > 0; i--) {
    const a = runs[i - 1]!;
    const b = runs[i]!;
    if ("t" in a && "t" in b && a.rPr === b.rPr && a.link === b.link && !a.set && !b.set) {
      a.t += b.t;
      runs.splice(i, 1);
    }
  }
}

export function parseMarks(rPr: Element | undefined): Marks {
  const m: Marks = {};
  if (!rPr) return m;
  const flag = (local: string, key: "bold" | "italic" | "strike") => {
    const v = onOff(wChild(rPr, local));
    if (v !== undefined) m[key] = v;
  };
  flag("b", "bold");
  flag("i", "italic");
  flag("strike", "strike");
  const u = wAttr(wChild(rPr, "u"), "val");
  if (u !== undefined) m.underline = u !== "none";
  const color = wAttr(wChild(rPr, "color"), "val");
  if (color && color !== "auto") m.color = color.toUpperCase();
  const hl = wAttr(wChild(rPr, "highlight"), "val");
  const shd = wAttr(wChild(rPr, "shd"), "fill");
  if (hl && hl !== "none") m.highlight = hl;
  else if (shd && shd !== "auto") m.highlight = shd.toUpperCase();
  const sz = wAttr(wChild(rPr, "sz"), "val");
  if (sz && Number.isFinite(Number(sz))) m.size = Number(sz) / 2;
  const fonts = wChild(rPr, "rFonts");
  const font = wAttr(fonts, "eastAsia") ?? wAttr(fonts, "ascii") ?? wAttr(fonts, "hAnsi");
  if (font) m.font = font;
  return m;
}

function roleForName(name: string): Role | undefined {
  const n = name.toLowerCase().trim();
  if (n === "title") return "title";
  if (n === "quote" || n === "intense quote") return "quote";
  const h = /^heading\s*(\d)$/.exec(n) ?? /^标题\s*(\d)$/.exec(n);
  if (h) return `h${Math.min(6, Math.max(1, Number(h[1])))}` as Role;
  return undefined;
}

function parseStyles(x: Xmldom, xml: string) {
  const root = parseXml(x, xml).documentElement;
  const raw: Record<string, { name: string; basedOn?: string; outline?: number; num?: { numId: string; level: number } }> = {};
  for (const s of wChildren(root, "style")) {
    if (wAttr(s, "type") !== "paragraph") continue;
    const id = wAttr(s, "styleId");
    if (!id) continue;
    const pPr = wChild(s, "pPr");
    const outline = pPr ? wAttr(wChild(pPr, "outlineLvl"), "val") : undefined;
    const numPr = pPr ? wChild(pPr, "numPr") : undefined;
    const numId = numPr ? wAttr(wChild(numPr, "numId"), "val") : undefined;
    raw[id] = {
      name: wAttr(wChild(s, "name"), "val") ?? id,
      basedOn: wAttr(wChild(s, "basedOn"), "val"),
      outline: outline !== undefined ? Number(outline) : undefined,
      num: numId ? { numId, level: Number((numPr && wAttr(wChild(numPr, "ilvl"), "val")) ?? 0) } : undefined,
    };
  }
  const styles: Record<string, StyleInfo> = {};
  const styleNum: Record<string, { numId: string; level: number }> = {};
  const resolve = (id: string, depth = 0): Role | undefined => {
    const s = raw[id];
    if (!s || depth > 10) return undefined;
    const own = roleForName(s.name) ?? roleForName(id);
    if (own) return own;
    if (s.outline !== undefined && s.outline < 6) return `h${s.outline + 1}` as Role;
    return s.basedOn ? resolve(s.basedOn, depth + 1) : undefined;
  };
  for (const [id, s] of Object.entries(raw)) {
    const role = resolve(id);
    styles[id] = { name: s.name, ...(role ? { role } : {}) };
    let cur: string | undefined = id;
    for (let d = 0; cur && d < 10; d++) {
      const num: { numId: string; level: number } | undefined = raw[cur]?.num;
      if (num) {
        styleNum[id] = num;
        break;
      }
      cur = raw[cur]?.basedOn;
    }
  }
  return { styles, styleNum };
}

function parseNumbering(x: Xmldom, xml: string): Record<string, boolean[]> {
  const root = parseXml(x, xml).documentElement;
  const abstract: Record<string, boolean[]> = {};
  for (const a of wChildren(root, "abstractNum")) {
    const levels: boolean[] = [];
    for (const lvl of wChildren(a, "lvl")) {
      const fmt = wAttr(wChild(lvl, "numFmt"), "val") ?? "decimal";
      levels[Number(wAttr(lvl, "ilvl") ?? 0)] = fmt !== "bullet" && fmt !== "none";
    }
    abstract[wAttr(a, "abstractNumId") ?? ""] = levels;
  }
  const out: Record<string, boolean[]> = {};
  for (const n of wChildren(root, "num")) {
    const id = wAttr(n, "numId");
    const abs = wAttr(wChild(n, "abstractNumId"), "val");
    if (id && abs !== undefined) out[id] = abstract[abs] ?? [];
  }
  return out;
}
