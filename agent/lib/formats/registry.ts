import path from "node:path";

/**
 * Format adapters. Each format owns its readers/writers under lib/formats/<format>/,
 * its tools (prefix `<format>_`), and a renderer preview component.
 */
export type DocFormat = "excel" | "word" | "report";

const BY_EXTENSION: Record<string, DocFormat> = {
  xlsx: "excel",
  xlsm: "excel",
  xls: "excel",
  csv: "excel",
  docx: "word",
  md: "report",
};

/** `doc` (legacy Word) is converted to .docx on import (formats/word/legacy.ts). */
export const IMPORTABLE_EXTENSIONS = ["xlsx", "xlsm", "xls", "csv", "docx", "doc"] as const;

/** Open-dialog filters, by kind of document. */
export const IMPORT_FILTERS = [
  { name: "支持的文档", extensions: [...IMPORTABLE_EXTENSIONS] },
  { name: "表格", extensions: ["xlsx", "xlsm", "xls", "csv"] },
  { name: "Word 文档", extensions: ["docx", "doc"] },
];

export function formatForPath(filePath: string): { format: DocFormat; ext: string } {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  const format = BY_EXTENSION[ext];
  // .doc is only ever imported (converted to .docx there); stored documents are never .doc.
  if (ext === "doc") throw new Error("旧版 .doc 文件需要先转换为 .docx");
  if (!format) {
    throw new Error(`不支持的文件类型 .${ext}（支持：${IMPORTABLE_EXTENSIONS.join(", ")}）`);
  }
  return { format, ext };
}
