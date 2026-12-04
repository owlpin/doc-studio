/**
 * Copy and paste within the app, the way Excel does it: a block copied from a sheet here and pasted
 * back keeps its formatting, and its formulas' relative references move with it (=A1 copied one row
 * down becomes =A2); after a cut they stay as they are, the cells having moved. Glide only puts text
 * on the clipboard, so what was copied is remembered here and recognised when the same text is pasted;
 * anything else (copied from another program) is pasted as plain values.
 */
import type { CellStyle } from "@/lib/bridge";

export type CopiedBlock = {
  /** Sheet coordinates of the top-left copied cell. */
  r0: number;
  c0: number;
  /** Raw content as the grid copies it: a formula as "=…", a value as text, "" for an empty cell. */
  raws: string[][];
  styles: (CellStyle | undefined)[][];
  cut: boolean;
};

/** The last block copied from a sheet (any sheet: copied on one, pasted on another). */
let last: CopiedBlock | null = null;

export const rememberCopy = (b: CopiedBlock | null) => {
  last = b;
};

/** The block copied here last, if `values` (what is being pasted) is its content. */
export function copiedBlock(values: readonly (readonly string[])[]): CopiedBlock | null {
  const b = last;
  if (!b || b.raws.length !== values.length) return null;
  for (let i = 0; i < values.length; i++) {
    const a = b.raws[i]!;
    const v = values[i]!;
    if (a.length !== v.length) return null;
    for (let j = 0; j < v.length; j++) if (a[j] !== v[j]) return null;
  }
  return b;
}

/** Every formatting field set: pasted formatting replaces the cell's, as in Excel. */
function fullStyle(st: CellStyle | undefined): CellStyle {
  return {
    bold: st?.bold ?? false,
    italic: st?.italic ?? false,
    color: st?.color ?? "auto",
    fill: st?.fill ?? "none",
    align: st?.align ?? "general",
    numFmt: st?.numFmt ?? "General",
    underline: st?.underline ?? false,
    wrap: st?.wrap ?? false,
    // Size, font and vertical alignment only when the copied cell has them (no "default" to set otherwise).
    ...(st?.fontSize ? { fontSize: st.fontSize } : {}),
    ...(st?.fontName ? { fontName: st.fontName } : {}),
    ...(st?.valign ? { valign: st.valign } : {}),
    border: {
      top: st?.border?.top ?? "none",
      right: st?.border?.right ?? "none",
      bottom: st?.border?.bottom ?? "none",
      left: st?.border?.left ?? "none",
    },
  };
}

/** No visible formatting (nothing to paste over an equally plain cell). */
function plain(st: CellStyle | undefined | null): boolean {
  if (!st) return true;
  return (
    !st.bold &&
    !st.italic &&
    (!st.color || st.color === "auto") &&
    (!st.fill || st.fill === "none") &&
    (!st.align || st.align === "general") &&
    (!st.numFmt || st.numFmt === "General") &&
    !st.underline &&
    !st.wrap &&
    !st.fontSize &&
    !st.fontName &&
    !st.valign &&
    !Object.values(st.border ?? {}).some((b) => b && b !== "none")
  );
}

export type FormatOp = { kind: "format"; r0: number; r1: number; c0: number; c1: number; style: CellStyle; grow: true };

/**
 * Format ops giving the block pasted at (r0, c0) the copied formatting: one per run of equal styles
 * in a row. `current` is a target cell's style now (null: not known), to skip plain over plain.
 */
export function pasteFormats(
  b: CopiedBlock,
  r0: number,
  c0: number,
  current: (r: number, c: number) => CellStyle | undefined | null,
  fits: (r: number, c: number) => boolean,
): FormatOp[] {
  const ops: FormatOp[] = [];
  b.styles.forEach((row, i) => {
    let run: FormatOp | null = null;
    let runKey = "";
    for (let j = 0; j < row.length; j++) {
      const r = r0 + i;
      const c = c0 + j;
      const st = row[j];
      const cur = current(r, c);
      const skip = !fits(r, c) || (plain(st) && cur !== null && plain(cur));
      const style = fullStyle(st);
      const key = skip ? "" : JSON.stringify(style);
      if (run && key === runKey) {
        run.c1 = c;
        continue;
      }
      run = skip ? null : { kind: "format", r0: r, r1: r, c0: c, c1: c, style, grow: true };
      runKey = key;
      if (run) ops.push(run);
    }
  });
  return ops;
}
