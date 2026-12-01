import { defineTool } from "eve/tools";
import { z } from "zod";
import { drafts, loadExcelDoc } from "../lib/excel-context";
import { draftOutcome, summarizeDiffs } from "../lib/drafts/describe";
import type { DraftOp } from "../lib/drafts/ops";
import { docIdSchema } from "../lib/formats/excel/schemas";
import { store } from "../lib/context";

const actionSchema = z.discriminatedUnion("type", [
  z.object({ type: z.literal("add"), name: z.string(), position: z.number().int().min(1).optional().describe("放在第几个位置（1 起），默认最后") }),
  z.object({ type: z.literal("rename"), sheet: z.string(), name: z.string() }),
  z.object({ type: z.literal("duplicate"), sheet: z.string(), name: z.string() }),
  z.object({ type: z.literal("delete"), sheet: z.string() }),
  z.object({ type: z.literal("move"), sheet: z.string(), position: z.number().int().min(1) }),
]);

export default defineTool({
  // Low-frequency: kept out of the tool list sent on every call; found via eve__search, called via eve__tool.
  deferred: true,
  label: { start: ({ actions }) => `管理工作表（${actions.length} 项）` },
  description:
    "新建、重命名、复制、删除、移动工作表，写入草稿并等待用户确认。重命名会自动更新其他表公式里的引用；" +
    "删除后指向它的公式会变成 #REF!，删除前先告知用户。新建的表之后可用 excel_edit 写入内容。",
  inputSchema: z.object({ docId: docIdSchema, actions: z.array(actionSchema).min(1).max(20) }),
  async execute({ docId, actions }, ctx) {
    const { meta } = await loadExcelDoc(docId);
    const ops: DraftOp[] = actions.map((a): DraftOp => {
      switch (a.type) {
        case "add":
          return { kind: "addSheet", sheet: a.name, at: a.position === undefined ? undefined : a.position - 1 };
        case "rename":
          return { kind: "renameSheet", sheet: a.sheet, name: a.name };
        case "duplicate":
          return { kind: "duplicateSheet", sheet: a.sheet, name: a.name };
        case "delete":
          return { kind: "deleteSheet", sheet: a.sheet };
        case "move":
          return { kind: "moveSheet", sheet: a.sheet, to: a.position - 1 };
      }
    });
    const verbs = { add: "新建", rename: "重命名", duplicate: "复制", delete: "删除", move: "移动" } as const;
    const label = actions.map((a) => `${verbs[a.type]}工作表「${"sheet" in a ? a.sheet : a.name}」`).slice(0, 3).join("、");
    const { entry, logs, diffs, after } = await drafts().addEntry(docId, { author: "agent", label, ops });
    return {
      docId,
      name: meta.name,
      entryId: entry.id,
      status: entry.status,
      label: entry.label,
      log: logs,
      changes: summarizeDiffs(diffs),
      sheets: after.sheets.map((s) => s.name),
    };
  },
  toModelOutput(out) {
    return { type: "text", value: [draftOutcome(out), ...out.log.map((l) => `- ${l}`), `修改后的工作表：${out.sheets.join("、")}`].join("\n") };
  },
});
