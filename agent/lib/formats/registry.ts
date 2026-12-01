import path from "node:path";

/**
 * Format adapters. Each format owns its readers/writers under lib/formats/<format>/,
 * its tools (prefix `<format>_`), and a renderer preview component.
 */
export type DocFormat = "excel" | "word" | "report" | "pdf" | "image";

const BY_EXTENSION: Record<string, DocFormat> = {
  xlsx: "excel",
  xlsm: "excel",
  xls: "excel",
  csv: "excel",
  docx: "word",
  md: "report",
};

/**
 * Formats that can only be referenced from the computer in a chat message (`external`), read-only:
 * never imported into the workspace and never produced by a tool.
 */
const REFERENCE_ONLY: Record<string, DocFormat> = {
  pdf: "pdf",
  png: "image",
  jpg: "image",
  jpeg: "image",
  webp: "image",
  gif: "image",
};

export const IMAGE_MEDIA_TYPES: Record<string, string> = {
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  webp: "image/webp",
  gif: "image/gif",
};

/** `doc` (legacy Word) is converted to .docx on import (formats/word/legacy.ts). */
export const IMPORTABLE_EXTENSIONS = ["xlsx", "xlsm", "xls", "csv", "docx", "doc"] as const;

/** Open-dialog filters, by kind of document. */
export const IMPORT_FILTERS = [
  { name: "支持的文档", extensions: [...IMPORTABLE_EXTENSIONS] },
  { name: "表格", extensions: ["xlsx", "xlsm", "xls", "csv"] },
  { name: "Word 文档", extensions: ["docx", "doc"] },
];

/** Open-dialog filters for files referenced in a chat message: the workspace formats, PDF and images. */
export const REFERENCE_FILTERS = [
  { name: "支持的文件", extensions: [...IMPORTABLE_EXTENSIONS, ...Object.keys(REFERENCE_ONLY)] },
  ...IMPORT_FILTERS.slice(1),
  { name: "PDF", extensions: ["pdf"] },
  { name: "图片", extensions: Object.keys(IMAGE_MEDIA_TYPES) },
];

/** `reference`: also accept the formats only a chat message may reference (PDF, images). */
export function formatForPath(filePath: string, opts: { reference?: boolean } = {}): { format: DocFormat; ext: string } {
  const ext = path.extname(filePath).slice(1).toLowerCase();
  const format = BY_EXTENSION[ext] ?? (opts.reference ? REFERENCE_ONLY[ext] : undefined);
  // .doc is only ever imported (converted to .docx there); stored documents are never .doc.
  if (ext === "doc") throw new Error("旧版 .doc 文件需要先转换为 .docx");
  if (!format) {
    throw new Error(`不支持的文件类型 .${ext}（支持：${IMPORTABLE_EXTENSIONS.join(", ")}）`);
  }
  return { format, ext };
}
