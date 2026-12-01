import { mkdtemp } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { defineEvalConfig } from "eve/evals";
import { DocumentStore } from "../agent/lib/document-store";
import { makeSalesXlsx, makeSampleDocx } from "../tests/helpers";

async function makeBigXlsx(file: string) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet("订单");
  ws.addRow(["订单号", "日期", "区域", "客户", "产品", "数量", "单价", "备注"]);
  const regions = ["华东", "华南", "华北", "西南", "东北"];
  for (let i = 1; i <= 800; i++)
    ws.addRow([`SO-${String(i).padStart(5, "0")}`, `2026-${String((i % 12) + 1).padStart(2, "0")}-15`, regions[i % 5], `客户${i % 37}`,
      `产品${i % 9}`, (i % 20) + 1, 10 + (i % 7) * 5, `第 ${i} 笔订单，按合同约定分批发货，验收后开具发票`]);
  await wb.xlsx.writeFile(file);
}

// Evals call the real model (the subscription signed in under Settings). Setup seeds an isolated
// workspace before eve starts the local agent server, which inherits DOC_STUDIO_WORKSPACE.
export default defineEvalConfig({
  timeoutMs: 180_000,
  maxConcurrency: 2,
  async setup() {
    const dir = await mkdtemp(path.join(os.tmpdir(), "doc-studio-eval-"));
    const workspace = path.join(dir, "ws");
    process.env.DOC_STUDIO_WORKSPACE = workspace;
    const src = path.join(dir, "销售明细.xlsx");
    await makeSalesXlsx(src);
    const store = new DocumentStore(workspace);
    const sales = await store.importFile(src);
    const docxSrc = path.join(dir, "季度报告.docx");
    await makeSampleDocx(docxSrc);
    const report = await store.importFile(docxSrc);
    // A sheet far larger than one tool result may show the model (12,000 characters).
    const bigSrc = path.join(dir, "订单流水.xlsx");
    await makeBigXlsx(bigSrc);
    const big = await store.importFile(bigSrc);
    return { workspace, salesDocId: sales.id, reportDocId: report.id, bigDocId: big.id, store };
  },
});
