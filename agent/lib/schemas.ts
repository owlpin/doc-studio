import { z } from "zod";

/** Zod schemas shared by tools of every format. */
export const docIdSchema = z.string().describe("文档 ID（d_ 开头），来自 doc_list 或用户当前选中的文档");
