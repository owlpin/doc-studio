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

export const IMPORTABLE_EXTENSIONS = ["xlsx", "xlsm", "xls", "csv", "docx"] as const;

/** Open-dialog filters, by kind of document. */
export const IMPORT_FILTERS = [
  { name: "支持的文档", extensions: [...IMPORTABLE_EXTENSIONS] },
  { name: "表格", extensions: ["xlsx", "xlsm", "xls", "csv"] },
  { name: "Word 文档", extensions: ["docx"] },
];

export function formatForPath(filePath: string): { format: DocFormat; ext: string } {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  const format = BY_EXTENSION[ext];
  if (ext === "doc") throw new Error("暂不支持旧版 .doc 文件，请先在 Word / WPS 中另存为 .docx");
  if (!format) {
    throw new Error(`不支持的文件类型 .${ext}（支持：${IMPORTABLE_EXTENSIONS.join(", ")}）`);
  }
  return { format, ext };
}
