/**
 * Cell references the assistant writes in its replies (`销售!D2:D200`, `'一季度 明细'!B5`, `C:C`):
 * shown as links that go to that range in the preview, so a reader doesn't need to know A1 notation.
 */
import type { SheetSelection } from "@/components/preview/SheetPreview";

export type CellRef = { sheet: string | null; sel: SheetSelection };

const MAX_ROW = 1_048_575;
const REF = /^(?:(?:'((?:[^']|'')+)'|([^\s!'"`[\]]+))[!！])?\$?([A-Za-z]{1,3})\$?(\d*)(?::\$?([A-Za-z]{1,3})\$?(\d*))?$/;

const TIME_PARTS = new Set(["HH", "H", "MM", "M", "SS", "S", "DD", "D", "YY"]);

function col(letters: string) {
  let n = 0;
  for (const ch of letters.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

/** `销售!D2:D200` → { sheet: "销售", sel }; null when the text isn't a cell or range reference. */
export function parseCellRef(text: string): CellRef | null {
  const m = REF.exec(text.trim());
  if (!m) return null;
  const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] ?? null);
  const [, , , c0s, r0s, c1s, r1s] = m;
  const c0 = col(c0s!);
  if (c0 > 16_383) return null;
  if (c1s === undefined) {
    // A single cell needs a row: "SUM" or "ABC" alone is a word, not a reference. Without a sheet
    // name it must be written in capitals, so `utf8`, `md5`, `x64`, `v2` stay code.
    if (!r0s || (sheet === null && c0s !== c0s!.toUpperCase())) return null;
    const r = Number(r0s) - 1;
    return r < 0 || r > MAX_ROW ? null : { sheet, sel: { r0: r, r1: r, c0, c1: c0 } };
  }
  // Without a sheet name a range is written in capitals too, and isn't a time or date format:
  // `a:b`, `min:max`, `mm:ss`, `HH:MM` stay code.
  if (sheet === null && (c0s !== c0s!.toUpperCase() || c1s !== c1s.toUpperCase())) return null;
  if (sheet === null && !r0s && TIME_PARTS.has(c0s!) && TIME_PARTS.has(c1s)) return null;
  const c1 = col(c1s);
  if (c1 > 16_383 || Boolean(r0s) !== Boolean(r1s)) return null;
  const ra = r0s ? Number(r0s) - 1 : 0;
  const rb = r1s ? Number(r1s) - 1 : MAX_ROW;
  if (ra < 0 || rb < 0 || ra > MAX_ROW || rb > MAX_ROW) return null;
  return { sheet, sel: { r0: Math.min(ra, rb), r1: Math.max(ra, rb), c0: Math.min(c0, c1), c1: Math.max(c0, c1) } };
}

const decode = (s: string) => s.replace(/&(amp|lt|gt|quot|#39);/g, (_, e: string) => ({ amp: "&", lt: "<", gt: ">", quot: '"', "#39": "'" })[e]!);

/**
 * Mark inline `<code>` spans holding a cell reference in sanitized HTML (adds only a fixed class and
 * role). Code blocks (`<pre><code>`) are left alone.
 */
export function markCellRefs(html: string): string {
  return html.replace(/(?<!<pre>)<code>([^<]{2,80})<\/code>/g, (whole, inner: string) =>
    parseCellRef(decode(inner)) ? `<code class="cell-ref" role="button" tabindex="0" title="在表格中查看">${inner}</code>` : whole,
  );
}
