import { z } from "zod";

/** Zod schemas shared by tools of every format. */
export const docIdSchema = z.string().describe("文档 ID（d_ 开头），来自用户当前打开、选中或引用的文档（clientContext），或工具生成的衍生文件");
