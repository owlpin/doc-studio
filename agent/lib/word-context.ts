import { store } from "./context";
import { autosave } from "./excel-context";
import type { DocMeta } from "./document-store";
import { WordDraftService, type WordMaterialized } from "./drafts/word-service";
import { describeRenames, GONE, type WordRenames } from "./drafts/word-ops";
import type { WordDoc } from "./formats/word/model";

let shared: WordDraftService | undefined;
export function wordDrafts(): WordDraftService {
  return (shared ??= new WordDraftService(store(), undefined, { autosave: autosave() }));
}

/** A Word document as the agent sees it: the saved file plus its draft, so reading right after an edit shows the edit. */
export async function loadWordDoc(docId: string): Promise<{ meta: DocMeta; path: string; doc: WordDoc; draft: WordMaterialized }> {
  const m = await wordDrafts().load(docId);
  return { meta: m.meta, path: m.path, doc: { ...m.initial, blocks: m.current }, draft: m };
}

/** Model-facing sentence about where a Word change went and what happens next. */
export function wordOutcome(out: { name: string; docId: string; summary: string }): string {
  return `已修改「${out.name}」（${out.docId}）：${out.summary}。已自动保存并记入变更记录，右侧预览显示修改后的结果，用户可在「变更记录」中对比或撤销。`;
}

/**
 * Model-facing note about block ids a save renumbered (blocks are numbered by position, so inserting
 * or deleting one moves every id after it): without it the next edit lands on a neighbouring block.
 */
export function renumberNote(renames: WordRenames | undefined, inserted: string[] = []): string | null {
  if (renames === undefined) return null;
  // Blocks this change inserted are reported by their saved id: the model never saw the draft's.
  const seen = renames && Object.fromEntries(Object.entries(renames).filter(([from, to]) => to !== GONE && !inserted.includes(from)));
  if (seen && !Object.keys(seen).length) return null;
  const list = seen && describeRenames(seen);
  if (!list) return "注意：保存后块 id 已按位置重新编号，之前读到的块 id 不能再用。继续修改前先用 word_read / word_inspect 重新读取。";
  return `注意：保存后块 id 已按位置重新编号（旧 → 新）：${list}。之后一律用新 id，未列出的块 id 不变。`;
}
