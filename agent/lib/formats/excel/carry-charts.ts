import path from "node:path";
import { CT } from "./native-chart";
import { openXlsx, REL, relsPathOf, type XlsxPackage } from "./package";

/**
 * ExcelJS drops charts when it reads and rewrites a workbook. After a draft is written from an
 * .xlsx base, this copies each original sheet's drawing (charts, shapes, and the parts they use)
 * from the base into the output, rewriting renamed sheets in chart formulas. Returns warnings
 * for what couldn't be carried over or may need checking.
 */

export type SheetFate = {
  /** Sheet name in the base. */
  from: string;
  /** Sheet name in the output. */
  to: string;
  /** Rows or columns were inserted, deleted or moved. */
  restructured: boolean;
};

const ENTITIES: Record<string, string> = { apos: "'", quot: '"', lt: "<", gt: ">", amp: "&" };
const decodeXml = (s: string) => s.replace(/&(apos|quot|lt|gt|amp);/g, (_, e: string) => ENTITIES[e]!);
const encodeXml = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
/** `'Quoted Name'!` or a bare `Name!` (after a start/separator, so `Sheet10!` isn't `Sheet1!`). */
const SHEET_REF = /'((?:[^']|'')+)'!|(^|[(,\s])([A-Za-z_一-鿿][\w.一-鿿]*)!/g;

/**
 * `'Sheet'!` / `Sheet!` references inside chart formulas, renamed through `renames` in one pass
 * (so swaps and chains like A→B, B→C don't compound), XML-decoded before and encoded after.
 */
export function renameInFormulas(xml: string, renames: Map<string, string>): string {
  if (!renames.size) return xml;
  const quote = (s: string) => `'${s.replace(/'/g, "''")}'`;
  return xml.replace(/(<c:f>)([^<]*)(<\/c:f>)/g, (whole, open: string, f: string, close: string) => {
    let changed = false;
    const out = decodeXml(f).replace(SHEET_REF, (m, quoted: string | undefined, pre: string | undefined, bare: string | undefined) => {
      const to = renames.get(quoted !== undefined ? quoted.replace(/''/g, "'") : bare!);
      if (to === undefined) return m;
      changed = true;
      return `${quoted !== undefined ? "" : pre}${quote(to)}!`;
    });
    return changed ? open + encodeXml(out) + close : whole;
  });
}

/** Sheet names a chart's formulas refer to. */
function referencedSheets(xml: string): Set<string> {
  const names = new Set<string>();
  for (const [, f] of xml.matchAll(/<c:f>([^<]*)<\/c:f>/g)) {
    const s = decodeXml(f!);
    for (const m of s.matchAll(/'((?:[^']|'')+)'!|([^'!(),\s]+)!/g)) names.add(m[1] ? m[1].replace(/''/g, "'") : m[2]!);
  }
  return names;
}

export async function carryOverCharts(opts: { base: Buffer; out: Buffer; sheets: SheetFate[] }): Promise<{ out: Buffer; warnings: string[] }> {
  const base = await openXlsx(opts.base);
  const baseSheets = await base.sheets();
  const warnings: string[] = [];

  const chartsheets = [...baseSheets].filter(([, s]) => s.chartsheet).map(([n]) => n);
  if (chartsheets.length) warnings.push(`图表工作表「${chartsheets.join("、")}」不会保留，请在原文件中查看`);

  // Base sheets whose drawing holds charts, or shapes (text boxes, arrows…), which ExcelJS drops too.
  // A drawing of pictures only is rewritten by ExcelJS itself.
  const withCharts: { fate: SheetFate | undefined; name: string; drawing: string }[] = [];
  for (const [name, s] of baseSheets) {
    if (s.chartsheet) continue;
    const drawing = await base.drawingOf(s.part);
    if (!drawing) continue;
    const charts = (await base.rels(drawing)).some((r) => r.type === REL.chart);
    if (!charts && !/<(?:\w+:)?(?:sp|grpSp|cxnSp)\b/.test((await base.text(drawing)) ?? "")) continue;
    withCharts.push({ name, drawing, fate: opts.sheets.find((f) => f.from === name) });
  }
  if (!withCharts.length) return { out: opts.out, warnings };

  const out = await openXlsx(opts.out);
  const outSheets = await out.sheets();
  const renames = new Map(opts.sheets.filter((f) => f.from !== f.to).map((f) => [f.from, f.to]));
  const kept = new Set(opts.sheets.map((f) => f.from));
  const restructured = new Set(opts.sheets.filter((f) => f.restructured).map((f) => f.from));
  const copier = partCopier(base, out, renames);

  for (const { name, drawing, fate } of withCharts) {
    if (!fate) continue; // the sheet was deleted, and its charts with it
    const target = outSheets.get(fate.to);
    if (!target || target.chartsheet) continue;
    if (await out.drawingOf(target.part)) {
      // ExcelJS wrote its own drawing (the sheet has pictures): don't merge two drawings.
      warnings.push(`工作表「${fate.to}」中的图表或文本框未能保留（与图片在同一工作表），请在原文件中复制`);
      continue;
    }
    const copied = await copier.copy(drawing);
    await out.attachDrawing(target.part, copied);

    const refs = new Set<string>();
    for (const r of await base.rels(drawing)) if (r.type === REL.chart) for (const s of referencedSheets((await base.text(r.target)) ?? "")) refs.add(s);
    const gone = [...refs].filter((s) => baseSheets.has(s) && !kept.has(s));
    const moved = [...refs].filter((s) => restructured.has(s));
    if (gone.length) warnings.push(`工作表「${fate.to}」的图表引用了已删除的工作表「${gone.join("、")}」，在 Excel 中会显示为 #REF!`);
    else if (moved.length || fate.restructured)
      warnings.push(`工作表「${fate.to}」的图表已保留，但「${[...new Set([...moved, ...(fate.restructured ? [name] : [])])].join("、")}」的行列有变化，请在 Excel 中核对图表的数据范围`);
  }
  await out.addContentTypes(copier.contentTypes);
  return { out: await out.save(), warnings };
}

/** Copies a part and everything it relates to from one package to another, under free names. */
function partCopier(from: XlsxPackage, to: XlsxPackage, renames: Map<string, string>) {
  const done = new Map<string, string>();
  const taken = new Set<string>();
  const contentTypes: { part: string; type: string }[] = [];

  /** Numbered parts (chart3.xml, colors3.xml) take the next free number; others keep their name if free. */
  const newName = (src: string) => {
    const ext = path.posix.extname(src);
    const m = /^(.*?)\d+(\.\w+)$/.exec(src);
    let name = src;
    if (m) name = to.freeName(m[1]!, m[2]!, taken);
    else if (to.zip.file(src) || taken.has(src)) name = to.freeName(`${src.slice(0, -ext.length || undefined)}-`, ext, taken);
    taken.add(name);
    return name;
  };

  async function copy(src: string): Promise<string> {
    const hit = done.get(src);
    if (hit) return hit;
    const dest = newName(src);
    done.set(src, dest);
    const file = from.zip.file(src);
    if (!file) return dest;
    if (/\.xml$/i.test(src)) {
      let xml = await file.async("string");
      if (/\/charts\/chart[^/]*\.xml$/.test(src)) xml = renameInFormulas(xml, renames);
      to.zip.file(dest, xml);
    } else to.zip.file(dest, await file.async("uint8array"));
    const type = (await from.contentType(src)) ?? (/\/charts\/chart\d+\.xml$/.test(src) ? CT.chart : undefined);
    if (type) contentTypes.push({ part: dest, type });

    const rels = await from.rels(src);
    if (rels.length) {
      const relsDoc = from.parse((await from.text(relsPathOf(src)))!);
      const byId = new Map(rels.map((r) => [r.id, r]));
      for (const el of Array.from(relsDoc.getElementsByTagName("Relationship") as unknown as ArrayLike<Element>)) {
        const r = byId.get(el.getAttribute("Id") ?? "");
        if (!r || r.external) continue;
        const child = await copy(r.target);
        el.setAttribute("Target", path.posix.relative(path.posix.dirname(dest), child));
      }
      to.zip.file(relsPathOf(dest), from.ser(relsDoc));
    }
    return dest;
  }

  return { copy, contentTypes };
}
