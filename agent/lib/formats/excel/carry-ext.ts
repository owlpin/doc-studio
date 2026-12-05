import type { SheetFate } from "./carry-charts";
import { NS, openXlsx } from "./package";

/**
 * Worksheet extensions ExcelJS drops when it rewrites a workbook: data validations of the newer kind
 * (x14, e.g. a dropdown whose list is on another sheet) and sparklines. After a draft is written
 * from an .xlsx base, each kept sheet gets its base sheet's back, with renamed sheets followed in
 * their formulas. Returns warnings for those that may need checking.
 */
const URIS = new Map([
  ["{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}", "下拉列表等数据验证"],
  ["{05C60535-1F16-4fd2-B633-F4F36F0B64E0}", "迷你图"],
]);

const quote = (s: string) => (/^[A-Za-z_À-￿][\w.À-￿]*$/.test(s) ? s : `'${s.replace(/'/g, "''")}'`);

/** `Sheet!` / `'Sheet'!` in a formula renamed through `renames` (one pass, so swaps don't compound). */
function renameSheets(f: string, renames: Map<string, string>): string {
  return f.replace(/'((?:[^']|'')+)'!|(^|[^\w.'À-￿])([A-Za-z_À-￿][\w.À-￿]*)!/g, (m, q: string | undefined, pre: string | undefined, bare: string | undefined) => {
    const to = renames.get((q !== undefined ? q.replace(/''/g, "'") : bare!).toLowerCase());
    return to === undefined ? m : `${q !== undefined ? "" : pre}${quote(to)}!`;
  });
}

export async function carryOverExtensions(opts: { base: Buffer; out: Buffer; sheets: SheetFate[] }): Promise<{ out: Buffer; warnings: string[] }> {
  const base = await openXlsx(opts.base);
  const baseSheets = await base.sheets();
  const found: { fate: SheetFate; exts: Element[] }[] = [];
  for (const fate of opts.sheets) {
    const s = baseSheets.get(fate.from);
    if (!s || s.chartsheet) continue;
    const xml = await base.read(s.part);
    if (!xml.includes("<extLst")) continue;
    const doc = base.parse(xml);
    const list = Array.from(doc.documentElement.childNodes as unknown as ArrayLike<Node>).find((n) => (n as Element).localName === "extLst") as Element | undefined;
    const exts = Array.from((list?.childNodes ?? []) as unknown as ArrayLike<Node>).filter(
      (n): n is Element => (n as Element).localName === "ext" && URIS.has((n as Element).getAttribute("uri") ?? ""),
    );
    if (exts.length) found.push({ fate, exts });
  }
  if (!found.length) return { out: opts.out, warnings: [] };

  const out = await openXlsx(opts.out);
  const outSheets = await out.sheets();
  const renames = new Map(opts.sheets.filter((f) => f.from !== f.to).map((f) => [f.from.toLowerCase(), f.to]));
  const restructured = new Set(opts.sheets.filter((f) => f.restructured).map((f) => f.from.toLowerCase()));
  const warnings: string[] = [];
  for (const { fate, exts } of found) {
    const target = outSheets.get(fate.to);
    if (!target || target.chartsheet) continue;
    const doc = out.parse(await out.read(target.part));
    const root = doc.documentElement;
    let list = Array.from(root.childNodes as unknown as ArrayLike<Node>).find((n) => (n as Element).localName === "extLst") as Element | undefined;
    const have = new Set(Array.from((list?.childNodes ?? []) as unknown as ArrayLike<Node>).map((n) => (n as Element).getAttribute?.("uri")));
    const kinds: string[] = [];
    let refsMoved = false;
    for (const ext of exts) {
      const uri = ext.getAttribute("uri")!;
      if (have.has(uri)) continue; // written by ExcelJS after all
      const copy = doc.importNode(ext, true) as Element;
      // Formulas (<xm:f>) follow renamed sheets; their own ranges stay as in the file.
      for (const f of Array.from(copy.getElementsByTagName("*") as unknown as ArrayLike<Element>)) {
        if (f.localName !== "f" || !f.textContent) continue;
        const text = f.textContent;
        if ([...restructured].some((n) => text.toLowerCase().includes(`${n}!`) || text.toLowerCase().includes(`${n}'!`))) refsMoved = true;
        const next = renameSheets(text, renames);
        if (next !== text) f.textContent = next;
      }
      if (!list) {
        list = doc.createElementNS(NS.main, "extLst");
        root.appendChild(list); // extLst is the worksheet's last child
      }
      list.appendChild(copy);
      kinds.push(URIS.get(uri)!);
    }
    if (!kinds.length) continue;
    out.zip.file(target.part, out.ser(doc));
    if (fate.restructured || refsMoved) warnings.push(`工作表「${fate.to}」的${[...new Set(kinds)].join("、")}已保留，但行列有变化，请在 Excel 中核对它们的范围`);
  }
  return { out: await out.save(), warnings };
}
