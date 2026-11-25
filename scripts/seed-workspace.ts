// Seeds a workspace with a sample workbook plus a transformed version and a report,
// using the real tools (no model). Usage: node scripts/seed-workspace.mjs <workspaceDir>
import path from "node:path";
import { makeSalesXlsx } from "../tests/helpers";

const ws = process.argv[2];
if (!ws) throw new Error("usage: seed-workspace <workspaceDir>");
process.env.DOC_STUDIO_WORKSPACE = ws;

const { DocumentStore } = await import("../agent/lib/document-store");
const transform = (await import("../agent/tools/excel_transform")).default as any;
const report = (await import("../agent/tools/report_generate")).default as any;
const ctx = {} as any;

const src = path.join(ws, "..", "销售明细.xlsx");
await makeSalesXlsx(src);
const doc = await new DocumentStore().importFile(src);
const t = await transform.execute(
  transform.inputSchema.parse({ docId: doc.id, ops: [{ op: "trim" }, { op: "dedupe" }, { op: "cast", column: "销量", to: "number" }] }),
  ctx,
);
const r = await report.execute(
  report.inputSchema.parse({
    title: "一月销售报告",
    summary: "华北销量最高（1,200）\n去重后共 4 条记录",
    sections: [
      {
        heading: "区域对比",
        markdown: "**华北**贡献了绝大部分销量，华东、华南次之。",
        chart: { docId: t.newDocId, type: "bar", title: "各区域销量", x: "区域", y: [{ column: "销量" }] },
      },
      { heading: "产品构成", markdown: "A 型占比最高。", chart: { docId: t.newDocId, type: "pie", title: "产品占比", x: "产品", y: [{ column: "销量" }] } },
    ],
  }),
  ctx,
);
console.log(JSON.stringify({ original: doc.id, cleaned: t.newDocId, report: r.docId }));
