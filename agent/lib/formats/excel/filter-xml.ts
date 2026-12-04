import type { SheetFilter } from "../../drafts/ops";
import { NS, openXlsx } from "./package";

/**
 * Write AutoFilter value criteria into a saved workbook: ExcelJS writes only the filter's range.
 * `filters` by sheet name; each sheet's <autoFilter> gets one <filterColumn> per criterion (blank
 * values as blank="1"), replacing any it had.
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
    for (const [col, values] of Object.entries(filter.criteria).sort((a, b) => Number(a[0]) - Number(b[0]))) {
      const fc = doc.createElementNS(NS.main, "filterColumn");
      fc.setAttribute("colId", String(Number(col) - filter.c0));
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
