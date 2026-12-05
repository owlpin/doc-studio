import type { SheetFilter } from "../../drafts/ops";
import { NS, openXlsx } from "./package";
import { parseFilter } from "./rules";

/** The AutoFilters of a workbook's sheets that have criteria, by sheet name. */
export async function fileFilters(buf: Buffer): Promise<{ name: string; filter: SheetFilter }[]> {
  const pkg = await openXlsx(buf);
  const out: { name: string; filter: SheetFilter }[] = [];
  for (const [name, part] of await pkg.sheets()) {
    if (part.chartsheet) continue;
    const xml = await pkg.read(part.part);
    const tail = xml.slice(xml.indexOf("</sheetData>") + 1);
    const filter = xml.includes("<filterColumn") ? parseFilter(tail) : undefined;
    if (filter && (Object.keys(filter.criteria).length || filter.kept)) out.push({ name, filter });
  }
  return out;
}

/**
 * Write AutoFilter value criteria into a saved workbook: ExcelJS writes only the filter's range.
 * `filters` by sheet name; each sheet's <autoFilter> gets one <filterColumn> per criterion (blank
 * values as blank="1") and per criterion kept from the source file, replacing any it had.
 */
export async function writeFilterCriteria(buf: Buffer, filters: { name: string; filter: SheetFilter }[]): Promise<Buffer> {
  const pkg = await openXlsx(buf);
  const parts = await pkg.sheets();
  let changed = false;
  for (const { name, filter } of filters) {
    const part = parts.get(name);
    if (!part || part.chartsheet) continue;
    const doc = pkg.parse(await pkg.read(part.part));
    const af = doc.getElementsByTagNameNS(NS.main, "autoFilter")[0];
    if (!af) continue;
    while (af.firstChild) af.removeChild(af.firstChild);
    const cols = new Set([...Object.keys(filter.criteria), ...Object.keys(filter.kept ?? {})].map(Number));
    for (const col of [...cols].sort((a, b) => a - b)) {
      const fc = doc.createElementNS(NS.main, "filterColumn");
      fc.setAttribute("colId", String(col - filter.c0));
      const values = filter.criteria[col];
      if (!values) {
        // A criterion kept from the source file, as it was.
        const frag = pkg.parse(`<filterColumn xmlns="${NS.main}">${filter.kept![col]}</filterColumn>`).documentElement;
        for (let n = frag.firstChild; n; n = n.nextSibling) fc.appendChild(doc.importNode(n, true));
        af.appendChild(fc);
        continue;
      }
      const fs = doc.createElementNS(NS.main, "filters");
      if (values.includes("")) fs.setAttribute("blank", "1");
      for (const v of values) {
        if (v === "") continue;
        const f = doc.createElementNS(NS.main, "filter");
        f.setAttribute("val", v);
        fs.appendChild(f);
      }
      fc.appendChild(fs);
      af.appendChild(fc);
    }
    pkg.zip.file(part.part, pkg.ser(doc));
    changed = true;
  }
  return changed ? pkg.save() : buf;
}
