import { store } from "./context";
import type { DocMeta } from "./document-store";
import { readDocx } from "./formats/word/read";
import type { WordDoc } from "./formats/word/model";

export async function wordMeta(docId: string): Promise<DocMeta> {
  const meta = await store().get(docId);
  if (meta.format !== "word") throw new Error(`文档「${meta.name}」不是 Word 文档（格式：${meta.format}），请用对应格式的工具。`);
  return meta;
}

/** A Word document as the agent sees it. */
export async function loadWordDoc(docId: string): Promise<{ meta: DocMeta; path: string; doc: WordDoc }> {
  const meta = await wordMeta(docId);
  const path = store().filePath(meta);
  return { meta, path, doc: await readDocx(path) };
}
