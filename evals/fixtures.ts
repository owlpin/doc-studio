// Workbooks the way beginners have them, one per eval that edits, so concurrent evals never touch
// the same file. Each builder writes a fresh .xlsx; evals.config.ts imports them into the workspace.

type Ws = import("exceljs").Worksheet;

async function write(file: string, build: (wb: import("exceljs").Workbook) => void) {
  const ExcelJS = (await import("exceljs")).default;
  const wb = new ExcelJS.Workbook();
  build(wb);
  await wb.xlsx.writeFile(file);
}
const rows = (ws: Ws, data: unknown[][]) => data.forEach((r) => ws.addRow(r));

/** 部门 merged over its people, a title row, and a 合计 row: totals per 部门 are 18000 / 17000. */
export const payroll = (file: string) =>
  write(file, (wb) => {
    const ws = wb.addWorksheet("工资");
    rows(ws, [
      ["2026 年 11 月工资表"],
      ["部门", "姓名", "工资"],
      ["销售部", "张三", 5000],
      [null, "李四", 6000],
      [null, "王五", 7000],
      ["技术部", "赵六", 9000],
      [null, "钱七", 8000],
      ["合计", null, { formula: "SUM(C3:C7)", result: 35000 }],
    ]);
    ws.mergeCells("A1:C1");
    ws.mergeCells("A3:A5");
    ws.mergeCells("A6:A7");
  });

/** Names to fill salaries into: 周八 has no salary record, 李四 has a trailing space. */
export const roster = (file: string) =>
  write(file, (wb) => {
    rows(wb.addWorksheet("名单"), [["姓名", "部门"], ["张三", "销售部"], ["李四 ", "销售部"], ["赵六", "技术部"], ["周八", "行政部"]]);
  });

export const salaries = (file: string) =>
  write(file, (wb) => {
    rows(wb.addWorksheet("工资"), [["姓名", "工资"], ["赵六", 9000], ["张三", 5000], ["李四", 6000], ["钱七", 8000]]);
  });

/** Customers listed twice under the same phone number (with a later, different 登记日期): 6 rows, 4 unique phones. */
export const customers = (file: string) =>
  write(file, (wb) => {
    const ws = wb.addWorksheet("客户");
    rows(ws, [
      ["客户", "手机号", "登记日期"],
      ["王丽", "13800000001", "2026-01-03"],
      ["陈强", "13800000002", "2026-01-04"],
      ["王丽", "13800000001", "2026-02-10"],
      ["刘洋", "13800000003", "2026-02-11"],
      ["陈强", "13800000002", "2026-03-01"],
      ["孙敏", "13800000004", "2026-03-02"],
    ]);
  });

/** Dates typed every way: all of them convert to 2026-01-05 … 2026-01-09. */
export const mixedDates = (file: string) =>
  write(file, (wb) => {
    const ws = wb.addWorksheet("订单");
    rows(ws, [
      ["订单号", "下单日期", "金额"],
      ["A001", new Date(Date.UTC(2026, 0, 5)), 100],
      ["A002", "2026/1/6", 200],
      ["A003", "2026年1月7日", 300],
      ["A004", "2026.1.8", 400],
      ["A005", "2026-1-9", 500],
    ]);
    ws.getCell("B2").numFmt = "yyyy-mm-dd";
  });

/** ID numbers typed as numbers (digits lost, shown as 1.10101E+17), amounts stored as text, a 合计 row. */
export const reimbursements = (file: string) =>
  write(file, (wb) => {
    const ws = wb.addWorksheet("报销");
    rows(ws, [
      ["姓名", "身份证号", "报销金额"],
      ["张三", 110101199001011234, "1,200"],
      ["李四", 110101199202022345, "¥350"],
      ["王五", 110101198803033456, 480],
      ["赵六", 110101199504044567, " 270 "],
      ["合计", null, 2300],
    ]);
  });

/** Sales per person; the eval asks for a 提成 column at 5% as a formula. */
export const commission = (file: string) =>
  write(file, (wb) => {
    rows(wb.addWorksheet("业绩"), [["姓名", "销售额"], ["张三", 12000], ["李四", 8000], ["王五", 15000], ["赵六", 6000]]);
  });

/** Three monthly sheets with the same columns: 3 + 2 + 4 = 9 rows. */
export const months = (file: string) =>
  write(file, (wb) => {
    const data: Record<string, unknown[][]> = {
      "1月": [["华东", "甲", 100], ["华南", "乙", 200], ["华北", "丙", 300]],
      "2月": [["华东", "丁", 150], ["华南", "戊", 250]],
      "3月": [["华东", "己", 120], ["华南", "庚", 220], ["华北", "辛", 320], ["西南", "壬", 420]],
    };
    for (const [name, list] of Object.entries(data)) rows(wb.addWorksheet(name), [["区域", "客户", "金额"], ...list]);
  });
