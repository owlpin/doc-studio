/** Side-by-side comparisons for the preview: a draft against its base, or one saved version against another. */
import type { Block } from "../formats/word/model";
import { previewBlocks, previewImages } from "../formats/word/preview";
import type { DraftState, SheetState } from "../drafts/engine";
import type { DraftService } from "../drafts/service";
import type { WordDraftService } from "../drafts/word-service";
import { alignByContent as alignSheetsByContent, alignByOrigin, alignOneSided, type SheetAlign } from "./sheet-align";
import { alignByContent as alignBlocksByContent, alignById, type WordAlign, type WordRow } from "./word-align";

export type CompareSpec = { kind: "draft"; docId: string } | { kind: "versions"; leftId: string; rightId: string };

/** One side of a comparison: a document at a stage (saved file, base of the pending changes, or what the preview shows). */
export type CompareSide = { docId: string; stage: "saved" | "base" | "current" };

export type WordCompare = WordAlign & { kind: "word"; images: { left: Record<string, string>; right: Record<string, string> } };

export type SheetWindow = {
  name: string;
  rowCount: number;
  colCount: number;
  rows: (string | number | boolean | null)[][];
  formulas: [number, number, string][];
  styles: [number, number, import("../drafts/ops").CellStyle][];
};

export type CompareSheetTab = { name: string; left: string | null; right: string | null };

export type ExcelCompare = {
  kind: "excel";
  sides: { left: CompareSide; right: CompareSide };
  sheets: CompareSheetTab[];
  /** Display name of the compared sheet (its name on the right, or on the left if it was removed). */
  sheet: string;
  align: SheetAlign;
  left: SheetWindow | null;
  right: SheetWindow | null;
  /** Content version of each side's sheet; rows fetched under another rev are stale. */
  rev: { left: string; right: string };
};

const WINDOW = 500;
const MAX_ROWS_PER_FETCH = 20_000;

const stateIds = new WeakMap<object, number>();
let nextStateId = 1;
const idOf = (o: object) => {
  let id = stateIds.get(o);
  if (id === undefined) stateIds.set(o, (id = nextStateId++));
  return id;
};

export class CompareService {
  /** Sheet alignments by (left sheet state, right sheet state): states are replaced, never mutated, when content changes. */
  private aligned = new WeakMap<object, WeakMap<object, SheetAlign>>();

  constructor(
    private readonly sheets: DraftService,
    private readonly words: WordDraftService,
  ) {}

  async word(spec: CompareSpec): Promise<WordCompare> {
    let before: Block[];
    let after: Block[];
    let align: WordAlign;
    let images: WordCompare["images"];
    if (spec.kind === "draft") {
      const m = await this.words.load(spec.docId);
      before = m.pending.length ? m.applied : m.initial.blocks;
      after = m.current;
      align = alignById(before, after);
      const img = await previewImages(m.path, m.initial.blocks);
      images = { left: img, right: img };
    } else {
      const [l, r] = await Promise.all([this.words.load(spec.leftId), this.words.load(spec.rightId)]);
      before = l.initial.blocks;
      after = r.initial.blocks;
      align = alignBlocksByContent(before, after);
      const [li, ri] = await Promise.all([previewImages(l.path, before), previewImages(r.path, after)]);
      images = { left: li, right: ri };
    }
    // The renderer has no use for raw XML: send blocks as the preview does.
    const lean = new Map<Block, Block>();
    const p = (b: Block) => {
      let x = lean.get(b);
      if (!x) lean.set(b, (x = previewBlocks([b])[0]!));
      return x;
    };
    const rows = align.rows.map((row): WordRow => {
      const out = { ...row } as WordRow & { left?: Block; right?: Block };
      if (out.left) out.left = p(out.left);
      if (out.right) out.right = p(out.right);
      return out;
    });
    return { kind: "word", ...align, rows, images };
  }

  private sidesOf(spec: CompareSpec, pending: boolean): { left: CompareSide; right: CompareSide } {
    return spec.kind === "draft"
      ? { left: { docId: spec.docId, stage: pending ? "base" : "saved" }, right: { docId: spec.docId, stage: "current" } }
      : { left: { docId: spec.leftId, stage: "saved" }, right: { docId: spec.rightId, stage: "saved" } };
  }

  private async state(side: CompareSide): Promise<DraftState> {
    const m = await this.sheets.load(side.docId);
    return side.stage === "saved" ? m.initial : side.stage === "base" ? m.reviewBase : m.current;
  }

  async excel(spec: CompareSpec, sheet?: string): Promise<ExcelCompare> {
    const pending = spec.kind === "draft" ? (await this.sheets.load(spec.docId)).pending.length > 0 : false;
    const sides = this.sidesOf(spec, pending);
    const [before, after] = await Promise.all([this.state(sides.left), this.state(sides.right)]);

    // Pair sheets: a draft knows where each sheet came from; versions are paired by name.
    const tabs: CompareSheetTab[] = [];
    const leftUsed = new Set<string>();
    for (const s of after.sheets) {
      if (s.hidden) continue;
      const from = spec.kind === "draft" ? (s.sheetOrigin === null ? undefined : before.sheets.find((b) => b.name === s.sheetOrigin)) : before.sheets.find((b) => b.name === s.name);
      if (from) leftUsed.add(from.name);
      tabs.push({ name: s.name, left: from?.name ?? null, right: s.name });
    }
    before.sheets.forEach((b, i) => {
      if (b.hidden || leftUsed.has(b.name)) return;
      // Put a removed sheet after the sheet that preceded it on the left.
      const prev = before.sheets.slice(0, i).reverse().find((x) => leftUsed.has(x.name));
      const at = prev ? tabs.findIndex((t) => t.left === prev.name) + 1 : 0;
      tabs.splice(at, 0, { name: b.name, left: b.name, right: null });
      leftUsed.add(b.name);
    });
    if (!tabs.length) throw new Error("工作簿中没有可比较的工作表。");
    const chosen = tabs.find((t) => t.name === sheet) ?? tabs[0]!;
    const ls = chosen.left === null ? undefined : before.sheets.find((s) => s.name === chosen.left);
    const rs = chosen.right === null ? undefined : after.sheets.find((s) => s.name === chosen.right);

    const align = this.align(ls, rs, spec.kind === "draft");
    return {
      kind: "excel",
      sides,
      sheets: tabs,
      sheet: chosen.name,
      align,
      left: ls ? this.window(ls, 0, WINDOW) : null,
      right: rs ? this.window(rs, 0, WINDOW) : null,
      rev: { left: ls ? String(idOf(ls)) : "", right: rs ? String(idOf(rs)) : "" },
    };
  }

  private align(ls: SheetState | undefined, rs: SheetState | undefined, byOrigin: boolean): SheetAlign {
    if (!ls && !rs) throw new Error("找不到要比较的工作表。");
    if (!ls) return alignOneSided(rs!, "right");
    if (!rs) return alignOneSided(ls, "left");
    let inner = this.aligned.get(ls);
    if (!inner) this.aligned.set(ls, (inner = new WeakMap()));
    let a = inner.get(rs);
    if (!a) inner.set(rs, (a = byOrigin ? alignByOrigin(ls, rs) : alignSheetsByContent(ls, rs)));
    return a;
  }

  private window(s: SheetState, from: number, to: number): SheetWindow {
    return { name: s.name, rowCount: s.rows.length, colCount: s.colCount, ...this.sheets.slice(s, from, to) };
  }

  /** Rows [from, to) of one side's sheet, for lazy loading. */
  async rows(side: CompareSide, sheet: string, from: number, to: number) {
    const state = await this.state(side);
    const s = state.sheets.find((x) => x.name === sheet);
    if (!s) throw new Error(`找不到工作表「${sheet}」`);
    const start = Math.max(0, Math.floor(from));
    const end = Math.min(s.rows.length, Math.max(start, Math.floor(to)), start + MAX_ROWS_PER_FETCH);
    return { sheet: s.name, from: start, rowCount: s.rows.length, rev: String(idOf(s)), ...this.sheets.slice(s, start, end) };
  }
}
