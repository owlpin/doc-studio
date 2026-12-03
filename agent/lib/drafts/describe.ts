import type { SheetDiff } from "./engine";

export type ChangeSummary = { cells: number; addedRows: number; removedRows: number; addedCols: number; removedCols: number };

export function summarizeDiffs(diffs: SheetDiff[]): ChangeSummary {
  const s: ChangeSummary = { cells: 0, addedRows: 0, removedRows: 0, addedCols: 0, removedCols: 0 };
  for (const d of diffs) {
    s.cells += d.changedCount;
    s.addedRows += d.addedRows.length;
    s.removedRows += d.removedRowCount;
    s.addedCols += d.addedCols.length;
    s.removedCols += d.removedColCount;
  }
  return s;
}

export function describeChanges(c: ChangeSummary, logs: string[] = []): string {
  const parts = [
    c.cells && `修改 ${c.cells} 个单元格`,
    c.addedRows && `新增 ${c.addedRows} 行`,
    c.removedRows && `删除 ${c.removedRows} 行`,
    c.addedCols && `新增 ${c.addedCols} 列`,
    c.removedCols && `删除 ${c.removedCols} 列`,
  ].filter(Boolean);
  if (parts.length) return parts.join("，");
  // Formatting, freezing, sheet changes etc. change no cell values: say what was done instead.
  return logs.length ? logs.join("；") : "没有实际变化";
}

/** Model-facing sentence about where a change went and what happens next. */
export function draftOutcome(out: { name: string; docId: string; status: "applied" | "pending"; changes: ChangeSummary; log?: string[] }): string {
  const what = describeChanges(out.changes, out.log);
  return out.status === "pending"
    ? `已写入「${out.name}」（${out.docId}）：${what}。改动已在右侧预览中高亮，等待用户接受或拒绝，接受后自动保存。` +
        "后续读取该文档会看到包含这些改动的内容。"
    : `已修改「${out.name}」（${out.docId}）：${what}。已自动保存并记入变更记录，用户可在「变更记录」中对比或撤销。`;
}
