import type { Align, Block, Marks, Para, TableBlock, TableRow, TextRun } from "./model";
import { xmldom } from "./xml";

/**
 * HTML (as macOS textutil writes it from a .doc) to Word blocks: paragraphs with alignment, bold /
 * italic / underline / colour from tags and the page's CSS classes, headings, lists and tables.
 * Images, cell shading and fonts are left out. Used where textutil's own .docx writer would drop
 * the tables.
 */

type Style = Marks & { align?: Align };

const ALIGNS: Record<string, Align> = { left: "left", center: "center", right: "right", justify: "justify" };

/** `p.p1 { … }` / `span.s1 { … }` rules from <style>, keyed "tag.class". */
function cssClasses(html: string): Map<string, Style> {
  const out = new Map<string, Style>();
  for (const [, tag, cls, body] of html.matchAll(/(\w+)\.([\w-]+)\s*\{([^}]*)\}/g)) {
    const s: Style = {};
    for (const decl of body!.split(";")) {
      const [k, ...v] = decl.split(":");
      const key = k?.trim().toLowerCase();
      const val = v.join(":").trim().toLowerCase();
      if (!key || !val) continue;
      if (key === "text-align" && ALIGNS[val]) s.align = ALIGNS[val];
      else if (key === "color") {
        const hex = /^#([0-9a-f]{6})$/.exec(val)?.[1];
        if (hex) s.color = hex.toUpperCase();
      } else if (key === "font-weight" && (val === "bold" || Number(val) >= 600)) s.bold = true;
      else if (key === "font-style" && val === "italic") s.italic = true;
      else if (key === "text-decoration" && val.includes("underline")) s.underline = true;
      else if (key === "text-decoration" && val.includes("line-through")) s.strike = true;
      else if (key === "font") {
        if (/\bbold\b/.test(val)) s.bold = true;
        if (/\bitalic\b/.test(val)) s.italic = true;
      }
    }
    out.set(`${tag!.toLowerCase()}.${cls}`, s);
  }
  return out;
}

const tagOf = (n: Node) => (n.nodeType === 1 ? (n as Element).tagName.toLowerCase() : "");
const kids = (n: Node) => Array.from(n.childNodes as unknown as ArrayLike<Node>);

export async function htmlToBlocks(html: string): Promise<Block[]> {
  const css = cssClasses(html);
  const x = await xmldom();
  const doc = new x.DOMParser({ errorHandler: { warning: () => {}, error: () => {}, fatalError: () => {} } }).parseFromString(html, "text/html");
  const body = (doc.getElementsByTagName("body")[0] as Element | undefined) ?? doc.documentElement;
  const blocks: Block[] = [];
  let n = 0;
  const id = () => `h${n++}`;

  const classStyle = (el: Element): Style => {
    const tag = el.tagName.toLowerCase();
    const s: Style = {};
    for (const c of (el.getAttribute("class") ?? "").split(/\s+/).filter(Boolean)) Object.assign(s, css.get(`${tag}.${c}`));
    const align = el.getAttribute("align")?.toLowerCase();
    if (align && ALIGNS[align]) s.align = ALIGNS[align];
    return s;
  };

  /** Whitespace kept as written: textutil puts tabs in <span class="Apple-tab-span" style="white-space:pre">. */
  const preserves = (el: Element) => /\bApple-tab-span\b/.test(el.getAttribute("class") ?? "") || /white-space\s*:\s*pre/i.test(el.getAttribute("style") ?? "");

  /** Text runs of inline content, formatting inherited from `marks`. */
  const inline = (node: Node, marks: Marks, runs: TextRun[], pre = false) => {
    for (const c of kids(node)) {
      if (c.nodeType === 3) {
        const t = pre ? (c.nodeValue ?? "").replace(/\r\n?/g, "\n") : (c.nodeValue ?? "").replace(/[ \t\r\n]+/g, " ");
        if (t) pushRun(runs, t, marks);
        continue;
      }
      if (c.nodeType !== 1) continue;
      const tag = tagOf(c);
      if (tag === "br") pushRun(runs, "\n", marks);
      else if (tag === "img" || tag === "style" || tag === "script") continue;
      else {
        const m: Marks = { ...marks, ...withoutAlign(classStyle(c as Element)) };
        if (tag === "b" || tag === "strong") m.bold = true;
        if (tag === "i" || tag === "em") m.italic = true;
        if (tag === "u") m.underline = true;
        if (tag === "s" || tag === "strike" || tag === "del") m.strike = true;
        inline(c, m, runs, pre || preserves(c as Element));
      }
    }
  };

  const para = (el: Element, extra: Partial<Para> = {}): Para => {
    const style = classStyle(el);
    const runs: TextRun[] = [];
    inline(el, withoutAlign(style), runs);
    trimRuns(runs);
    // An empty paragraph comes as <p><br></p>: no text, not a paragraph holding a line break.
    if (runs.every((r) => !r.t.replace(/\n/g, ""))) runs.length = 0;
    return { type: "p", id: id(), role: "p", ...(style.align && style.align !== "left" && style.align !== "justify" ? { align: style.align } : {}), runs, ...extra };
  };

  const cellParas = (cell: Element): Para[] => {
    const ps = kids(cell).filter((c) => /^(p|h[1-6]|div)$/.test(tagOf(c))) as Element[];
    const out = ps.length ? ps.map((p) => para(p)) : [para(cell)];
    return out.map((p, i) => ({ ...p, id: `${p.id}.${i}` }));
  };

  const table = (el: Element): TableBlock => {
    const rows: TableRow[] = [];
    const collect = (node: Node) => {
      for (const c of kids(node)) {
        const tag = tagOf(c);
        if (tag === "tr") {
          const cells = kids(c).filter((d) => tagOf(d) === "td" || tagOf(d) === "th") as Element[];
          if (cells.length) rows.push({ cells: cells.map((d) => ({ paras: cellParas(d) })) });
        } else if (tag === "thead" || tag === "tbody" || tag === "tfoot") collect(c);
      }
    };
    collect(el);
    // Word wants a full grid: pad short rows.
    const width = Math.max(1, ...rows.map((r) => r.cells.length));
    for (const r of rows) while (r.cells.length < width) r.cells.push({ paras: [{ type: "p", id: id(), role: "p", runs: [] }] });
    return { type: "table", id: id(), rows };
  };

  const list = (el: Element, level: number) => {
    const ordered = tagOf(el) === "ol";
    for (const li of kids(el).filter((c) => tagOf(c) === "li") as Element[]) {
      const nested = kids(li).filter((c) => tagOf(c) === "ul" || tagOf(c) === "ol") as Element[];
      for (const s of nested) li.removeChild(s);
      blocks.push(para(li, { list: { ordered, level: Math.min(8, level) } }));
      for (const s of nested) list(s, level + 1);
    }
  };

  const walk = (node: Node) => {
    for (const c of kids(node)) {
      const tag = tagOf(c);
      const leafDiv = tag === "div" && !kids(c).some((k) => /^(p|table|ul|ol|div|h[1-6])$/.test(tagOf(k)));
      if (tag === "p" || leafDiv) blocks.push(para(c as Element));
      else if (/^h[1-6]$/.test(tag)) blocks.push(para(c as Element, { role: tag as Para["role"] }));
      else if (tag === "table") {
        const t = table(c as Element);
        if (t.rows.length) blocks.push(t);
      } else if (tag === "ul" || tag === "ol") list(c as Element, 0);
      else if (tag === "div" || tag === "blockquote" || tag === "center" || tag === "section") walk(c);
      else if (c.nodeType === 3 && c.nodeValue?.trim()) blocks.push({ type: "p", id: id(), role: "p", runs: [plainRun(c.nodeValue.trim())] });
    }
  };
  walk(body);
  return blocks;
}

function withoutAlign(s: Style): Marks {
  const { align: _align, ...marks } = s;
  // White text was usually on a dark cell shading that isn't kept: make it readable.
  if (marks.color === "FFFFFF") delete marks.color;
  // Black is the default colour.
  if (marks.color === "000000") delete marks.color;
  return marks;
}

const plainRun = (t: string): TextRun => ({ t, m: {} });

function pushRun(runs: TextRun[], t: string, marks: Marks) {
  const last = runs.at(-1);
  if (last && JSON.stringify(last.m) === JSON.stringify(marks)) last.t += t;
  else runs.push({ t, m: { ...marks }, ...(Object.keys(marks).length ? { set: { ...marks } } : {}) });
}

/** Drop leading/trailing spaces of a paragraph (HTML source indentation) and empty runs. */
function trimRuns(runs: TextRun[]) {
  if (runs[0]) runs[0].t = runs[0].t.replace(/^ +/, "");
  const last = runs.at(-1);
  if (last) last.t = last.t.replace(/ +$/, "");
  for (let i = runs.length - 1; i >= 0; i--) if (!runs[i]!.t) runs.splice(i, 1);
}
