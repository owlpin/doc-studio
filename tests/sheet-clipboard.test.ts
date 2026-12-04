import { describe, expect, it } from "vitest";
import { copiedBlock, pasteFormats, rememberCopy, type CopiedBlock } from "../app/components/preview/sheetClipboard";

const block = (over: Partial<CopiedBlock> = {}): CopiedBlock => ({
  r0: 0,
  c0: 0,
  raws: [
    ["1", "=A1*2"],
    ["", "x"],
  ],
  styles: [
    [{ bold: true }, { bold: true }],
    [undefined, { fill: "FFFF00" }],
  ],
  cut: false,
  ...over,
});

describe("sheet clipboard", () => {
  it("recognises the block copied here only when exactly its content is pasted", () => {
    rememberCopy(block());
    expect(copiedBlock([["1", "=A1*2"], ["", "x"]])).not.toBeNull();
    expect(copiedBlock([["1", "=A1*2"], ["", "y"]])).toBeNull();
    expect(copiedBlock([["1", "=A1*2"]])).toBeNull();
    rememberCopy(null);
    expect(copiedBlock([["1", "=A1*2"], ["", "x"]])).toBeNull();
  });

  it("pastes formatting as runs per row, replacing the target's, and skips plain over plain", () => {
    const ops = pasteFormats(block(), 5, 2, () => undefined, () => true);
    const none = { top: "none", right: "none", bottom: "none", left: "none" };
    const full = { italic: false, color: "auto", fill: "none", align: "general", numFmt: "General", underline: false, wrap: false, border: none };
    expect(ops).toEqual([
      { kind: "format", r0: 5, r1: 5, c0: 2, c1: 3, style: { ...full, bold: true }, grow: true },
      { kind: "format", r0: 6, r1: 6, c0: 3, c1: 3, style: { ...full, bold: false, fill: "FFFF00" }, grow: true },
    ]);
    // A plain source cell over a formatted one clears its formatting; over a cell not loaded too.
    const over = pasteFormats(block(), 5, 2, (r, c) => (r === 6 && c === 2 ? { fill: "FF0000" } : undefined), () => true);
    expect(over.find((o) => o.r0 === 6 && o.c0 === 2)?.style).toMatchObject({ fill: "none", bold: false });
    expect(pasteFormats(block(), 5, 2, () => null, () => true).some((o) => o.r0 === 6 && o.c0 === 2)).toBe(true);
    // Cells past the sheet's edge are left out.
    expect(pasteFormats(block(), 5, 2, () => undefined, (_r, c) => c < 3).map((o) => [o.c0, o.c1])).toEqual([[2, 2]]);
  });
});

describe("borderOps", () => {
  it("draws Excel's border kinds on a range", async () => {
    const { borderOps } = await import("../app/components/preview/sheetBorders");
    const sel = { r0: 1, r1: 3, c0: 0, c1: 2 };
    expect(borderOps(sel, "all")).toEqual([
      { kind: "format", r0: 1, r1: 3, c0: 0, c1: 2, style: { border: { top: { style: "thin" }, bottom: { style: "thin" }, left: { style: "thin" }, right: { style: "thin" } } }, grow: true },
    ]);
    expect(borderOps(sel, "outer").map((o) => "r0" in o && [o.r0, o.r1, o.c0, o.c1, Object.keys((o as any).style.border)[0]])).toEqual([
      [1, 1, 0, 2, "top"],
      [3, 3, 0, 2, "bottom"],
      [1, 3, 0, 0, "left"],
      [1, 3, 2, 2, "right"],
    ]);
    expect((borderOps(sel, "none")[0] as any).style.border).toEqual({ top: "none", bottom: "none", left: "none", right: "none" });
  });
});
