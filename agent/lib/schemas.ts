import { z } from "zod";

/** Zod schemas shared by tools of every format. */
export const docIdSchema = z.string().describe("文档 ID（d_ 开头），见 clientContext 或工具结果");
