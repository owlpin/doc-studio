import path from "node:path";

/**
 * Format adapters. Each format owns its readers/writers under lib/formats/<format>/,
 * its tools (prefix `<format>_`), and a renderer preview component.
 * Add Word later as: docx -> "word".
 */
export type DocFormat = "excel" | "report";

const BY_EXTENSION: Record<string, DocFormat> = {
  xlsx: "excel",
  xlsm: "excel",
  xls: "excel",
  csv: "excel",
  md: "report",
};

export const IMPORTABLE_EXTENSIONS = ["xlsx", "xlsm", "xls", "csv"] as const;

export function formatForPath(filePath: string): { format: DocFormat; ext: string } {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  const format = BY_EXTENSION[ext];
  if (!format) {
    throw new Error(`不支持的文件类型 .${ext}（支持：${IMPORTABLE_EXTENSIONS.join(", ")}）`);
  }
  return { format, ext };
}
