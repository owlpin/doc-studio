import type { DocumentStore } from "../../agent/lib/document-store";
import { readWorkbook, type SheetGrid } from "../../agent/lib/formats/excel/read";

/** A sheet of the saved file (edits are saved as they are made), as Excel would open it. */
export async function savedSheet(store: DocumentStore, docId: string, sheet?: string): Promise<SheetGrid | undefined> {
  const wb = await readWorkbook(store.filePath(await store.get(docId)));
  return sheet ? wb.sheets.find((s) => s.name === sheet) : wb.sheets[0];
}

/** Column `name` of a sheet whose header is in row 1, as values below it. */
export function column(sheet: SheetGrid | undefined, name: string): unknown[] | undefined {
  const c = sheet?.rows[0]?.findIndex((v) => typeof v === "string" && v.includes(name)) ?? -1;
  if (!sheet || c < 0) return undefined;
  return sheet.rows.slice(1).filter((r) => r.some((v) => v !== null)).map((r) => r[c] ?? null);
}

/** Reply text without thousands separators, so 18,000 and 18000 match alike. */
export const plain = (reply: string | undefined) => (reply ?? "").replace(/(\d),(?=\d{3})/g, "$1");
