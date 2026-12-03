---
description: 回答关于表格数据的问题、做统计分析或对比时使用。
---

# 表格分析流程

1. **定位文档**：优先使用用户消息附带的当前文档（clientContext.activeDoc）；引用了其他文件时用 `refs` / `selections` 里的 docId；用户提到的文件不在这些里时，请用户在输入框中引用它，不要猜。
2. **了解结构**：调用 `excel_inspect`。确认表头行是否识别正确（标题行、多级表头时可在后续调用中传 `headerRow`），留意类型为 `mixed` 的列和空值比例。
3. **计算**：所有数字都用 `excel_query` 算出来——筛选用 `filters`，分组汇总用 `groupBy` + `aggregates`，排名用 `sort` + `limit`。不要心算或从样例推断总体。
4. **核对**：结果异常（如合计为 0、分组过多）时，用 `excel_read_range` 查看原始单元格确认是否为文本数字、合并单元格或隐藏行导致。
5. **回答**：先给结论，再给关键数字和数据位置（如 `销售!D2:D200`）；需要时用 `excel_chart` 配图；用户要把图表放进 Excel 文件（"插入图表""做到表里""发给别人"）时传 `saveToWorkbook: true`，会生成一个含原生图表的衍生文件。说明口径（如"已排除空值"）。

## 常见陷阱
- 文本型数字（"1,200"）在 `excel_query` 的聚合中会自动转换，但在 `excel_inspect` 中列类型可能是 `mixed`，向用户说明并建议用 `excel_transform` 的 `cast` 修正。
- 日期列为 `YYYY-MM-DD` 字符串，可直接用 gte/lte 做区间筛选；按月统计时先用 `excel_transform` 的 `splitColumn` 或 `addColumn` 生成月份列。
- 同名列会被自动加后缀（如 `金额_2`）。
