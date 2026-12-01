import { FileImage, FileSpreadsheet, FileText, FileType2 } from "lucide-react";
import type { DocMeta } from "@/lib/bridge";

/** Icon and accent colour of a document, by format. */
export function docIcon(format: DocMeta["format"]) {
  if (format === "word") return { Icon: FileType2, color: "text-blue-600" };
  if (format === "report") return { Icon: FileText, color: "text-sky-600" };
  if (format === "pdf") return { Icon: FileText, color: "text-red-600" };
  if (format === "image") return { Icon: FileImage, color: "text-violet-600" };
  return { Icon: FileSpreadsheet, color: "text-emerald-600" };
}
