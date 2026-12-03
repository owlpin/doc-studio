import { writeFile } from "node:fs/promises";
import type { DocMeta, DocumentStore } from "./document-store";

export type BlankKind = "word" | "excel";

const EXT: Record<BlankKind, string> = { word: "docx", excel: "xlsx" };
const DEFAULT_NAME: Record<BlankKind, string> = { word: "未命名文档", excel: "未命名表格" };

/**
 * The file name for a new document: the user's name without characters files can't have,
 * with the kind's extension, made unique among `taken` with "（2）", "（3）"….
 */
export function blankName(kind: BlankKind, input: string, taken: Iterable<string>): string {
  const ext = EXT[kind];
  const stem =
    input
      .replace(/[\\/:*?"<>|\u0000-\u001f]/g, "")
      .trim()
      .replace(new RegExp(`\\.${ext}$`, "i"), "")
      .replace(/^\.+/, "")
      .trim()
      .slice(0, 80) || DEFAULT_NAME[kind];
  const used = new Set([...taken].map((n) => n.toLowerCase()));
  for (let i = 1; ; i++) {
    const name = i === 1 ? `${stem}.${ext}` : `${stem}（${i}）.${ext}`;
    if (!used.has(name.toLowerCase())) return name;
  }
}

/** A new, empty Word document or Excel workbook in the workspace (a root document of its own). */
export async function createBlankDoc(store: DocumentStore, kind: BlankKind, input: string, dir?: string): Promise<DocMeta> {
  const name = blankName(kind, input, (await store.list()).map((d) => d.name));
  return store.create({
    dir,
    name,
    ext: EXT[kind],
    parentIds: [],
    tool: "new",
    summary: "空白文档",
    write: async (out) => {
      if (kind === "word") {
        const { emptyDocx } = await import("./formats/word/template");
        await writeFile(out, await emptyDocx({ title: name.replace(/\.docx$/i, "") }));
      } else {
        const mod = (await import("exceljs")) as unknown as { default?: typeof import("exceljs") } & typeof import("exceljs");
        const ExcelJS = mod.default ?? mod;
        const wb = new ExcelJS.Workbook();
        wb.creator = "Doc Studio";
        wb.addWorksheet("Sheet1");
        await wb.xlsx.writeFile(out);
      }
    },
  });
}

/** A document created blank and not written to yet. */
export const isBlankSource = (d: Pick<DocMeta, "source">) => d.source.kind === "derived" && d.source.tool === "new";
