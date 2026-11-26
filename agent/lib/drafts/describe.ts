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
    ? `已写入「${out.name}」（${out.docId}）的草稿：${what}。改动已在右侧预览中高亮，等待用户接受或拒绝；原文件不变。` +
        "后续读取该文档会看到包含这些改动的内容。不要替用户保存，提醒用户确认后点「保存为新版本」。"
    : `已直接应用到「${out.name}」（${out.docId}）的草稿：${what}。用户可撤销；保存前原文件不变。`;
}
