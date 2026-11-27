import { mkdtemp } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { defineEvalConfig } from "eve/evals";
import { DocumentStore } from "../agent/lib/document-store";
import { makeSalesXlsx, makeSampleDocx } from "../tests/helpers";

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
    return { workspace, salesDocId: sales.id, reportDocId: report.id, store };
  },
});
