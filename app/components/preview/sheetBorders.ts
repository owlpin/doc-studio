/** Excel's border menu (所有框线, 外侧框线…) as format ops on a range. */
import type { CellStyle } from "@/lib/bridge";
import type { SheetOp, SheetSelection } from "./SheetPreview";

export type BorderKind = "all" | "outer" | "thickOuter" | "top" | "bottom" | "left" | "right" | "none";
export const BORDER_KINDS: [BorderKind, string][] = [
  ["all", "所有框线"],
  ["outer", "外侧框线"],
  ["thickOuter", "粗外侧框线"],
  ["bottom", "下框线"],
  ["top", "上框线"],
  ["left", "左框线"],
  ["right", "右框线"],
  ["none", "无框线"],
];

/** Format ops drawing a border kind on a range, as Excel's border menu does (sides it doesn't name keep theirs). */
export function borderOps(sel: SheetSelection, kind: BorderKind): SheetOp[] {
  const thin = { style: "thin" } as const;
  const op = (r0: number, r1: number, c0: number, c1: number, border: NonNullable<CellStyle["border"]>): SheetOp => ({
    kind: "format",
    r0,
    r1,
    c0,
    c1,
    style: { border },
    grow: true,
  });
  const { r0, r1, c0, c1 } = sel;
  const edge = (line: typeof thin | { style: "medium" }) => [
    op(r0, r0, c0, c1, { top: line }),
    op(r1, r1, c0, c1, { bottom: line }),
    op(r0, r1, c0, c0, { left: line }),
    op(r0, r1, c1, c1, { right: line }),
  ];
  switch (kind) {
    case "all":
      return [op(r0, r1, c0, c1, { top: thin, bottom: thin, left: thin, right: thin })];
    case "none":
      return [op(r0, r1, c0, c1, { top: "none", bottom: "none", left: "none", right: "none" })];
    case "outer":
      return edge(thin);
    case "thickOuter":
      return edge({ style: "medium" });
    case "top":
      return [op(r0, r0, c0, c1, { top: thin })];
    case "bottom":
      return [op(r1, r1, c0, c1, { bottom: thin })];
    case "left":
      return [op(r0, r1, c0, c0, { left: thin })];
    case "right":
      return [op(r0, r1, c1, c1, { right: thin })];
  }
}

