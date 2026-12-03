import { store } from "./context";
import { autosave } from "./excel-context";
import type { DocMeta } from "./document-store";
import { WordDraftService, type WordMaterialized } from "./drafts/word-service";
import type { WordDoc } from "./formats/word/model";

let shared: WordDraftService | undefined;
export function wordDrafts(): WordDraftService {
  return (shared ??= new WordDraftService(store(), undefined, { autosave: autosave() }));
}

/**
 * A Word document as the agent sees it: the saved file plus its draft (accepted and pending
 * changes), so reading right after an edit shows the edit.
 */
export async function loadWordDoc(docId: string): Promise<{ meta: DocMeta; path: string; doc: WordDoc; draft: WordMaterialized }> {
  const m = await wordDrafts().load(docId);
  return { meta: m.meta, path: m.path, doc: { ...m.initial, blocks: m.current }, draft: m };
}

/** Model-facing sentence about where a Word change went and what happens next. */
export function wordOutcome(out: { name: string; docId: string; status: "applied" | "pending"; summary: string }): string {
  return out.status === "pending"
    ? `已写入「${out.name}」（${out.docId}）：${out.summary}。改动已在右侧预览中标出，等待用户接受或拒绝（可以逐处拒绝），接受后自动保存。` +
        "后续读取该文档会看到包含这些改动的内容。"
    : `已修改「${out.name}」（${out.docId}）：${out.summary}。已自动保存并记入变更记录，右侧预览显示修改后的结果，用户可在「变更记录」中对比或撤销。`;
}
