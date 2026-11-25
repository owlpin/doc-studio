---
description: 用户要求清洗、整理、规范化、去重或批量修改表格数据时使用。
---

# 数据清洗流程

原则：**原文件永不修改**，`excel_transform` 每次生成一个新版本；把一次请求的所有步骤放进同一次调用。

1. **诊断**：`excel_inspect` 查看各列类型、空值数、不同值数；对可疑列用 `excel_query` 看分布（如 `groupBy` 该列 + `count`），用 `excel_read_range` 看原始值。
2. **拟定方案**：向用户简述将做哪些步骤和预计影响（如"去重约删除 12 行"）。影响较大或含义不明确的操作（删除行、删除列、覆盖值）先确认。
3. **推荐的步骤顺序**：
   1. `trim`（去除首尾/全角空白）
   2. `replace`（统一写法，如"华东区"→"华东"）
   3. `cast`（文本数字→number，各种日期写法→date）
   4. `fillNull`（按业务含义：数量补 0、分类沿用上一行 previous）
   5. `dedupe`（明确判重列）
   6. `deleteRows` / `keepRows`、`sort`、列操作
4. **执行**：调用 `excel_transform`。删除行较多时系统会请求用户审批。
5. **复核**：对新版本（返回的 `newDocId`）再次 `excel_inspect`，确认类型和行数符合预期，并告诉用户新文件名、变化摘要和 `warnings`（如公式转值、标题行未保留）。

## 合并 / 拆分
- 多个结构相同的表合并：`excel_write` 的 `sheets[].sources` 放多个来源，按列名纵向追加。
- 按某列拆成多个工作表：`excel_write` 的 `split`。
