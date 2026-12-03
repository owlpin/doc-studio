import type { DocMeta } from "@/lib/bridge";

/** A document created blank in the app that nothing has been written to yet (every change is saved, which sets savedAt). */
export function isBlankDoc(doc: Pick<DocMeta, "source" | "savedAt"> | null | undefined, draft?: { changes: number } | null): boolean {
  return !!doc && doc.source.kind === "derived" && doc.source.tool === "new" && !doc.savedAt && !draft?.changes;
}

/** Example requests for a blank document, by format. */
export const BLANK_PROMPTS: Record<"word" | "excel", string[]> = {
  word: ["写一份项目周报，包含本周进展、问题和下周计划", "起草一份会议通知", "写一份产品介绍，分为概述、功能、价格三节"],
  excel: ["建一个月度预算表：类别、预算、实际、差额，差额用公式", "建一个项目任务跟踪表", "建一个客户联系人表"],
};
