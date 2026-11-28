// Turns a raw recording (record.mjs) into the script doc-studio-site replays: the documents, the sheet before
// and after (with the draft's highlights), and each turn's steps as the app shows them (tool cards with their
// labels, the chart, the answers). Reasoning is dropped (the replay shows "思考中" between steps). Hand-editable.
// Usage: node scripts/demo/to-site.mjs <raw.json> <out.json>
import { readFileSync, writeFileSync } from "node:fs";

const [rawPath, outPath] = process.argv.slice(2);
if (!rawPath || !outPath) throw new Error("usage: to-site.mjs <raw.json> <out.json>");
const raw = JSON.parse(readFileSync(rawPath, "utf8"));

const ROWS = 20;
const SKILL = { "excel-analysis": "表格分析", "data-cleaning": "数据清洗", "report-writing": "报告撰写", "word-editing": "文档编辑", "word-writing": "文档写作" };
/** The label a tool card shows (as app/components/chat/ToolCard.tsx). */
const label = (p) => {
  const skill = /^(?:Load(?:ed|ing)?|Use[ds]?) skill[:\s]+(.+)$/i.exec(p.label ?? "")?.[1]?.trim();
  if (p.kind === "skill" || skill) return `加载技能：${SKILL[skill ?? p.name] ?? skill ?? p.name}`;
  return p.label ?? p.name;
};

const first = raw.snapshots[0];
const last = raw.snapshots.at(-1);
const docId = first.active ?? first.docs[0].id;
const before = first.previews[docId];
const after = last.previews[docId];
const doc = first.docs.find((d) => d.id === docId);

const turns = [];
for (const [i, m] of raw.messages.entries()) {
  if (m.role !== "user") continue;
  const reply = raw.messages[i + 1]?.role === "assistant" ? raw.messages[i + 1] : { parts: [] };
  const sent = m.parts[0]?.start ?? 0;
  const steps = [];
  for (const p of reply.parts) {
    const at = p.start - sent; // when it showed, ms after sending (the replay compresses the gaps)
    if (p.type === "text" && p.text?.trim()) steps.push({ kind: "text", at, text: p.text.trim() });
    if (p.type !== "tool" || p.kind === "control") continue;
    const step = { kind: "tool", at, label: label(p), ok: p.state === "completed" };
    const out = p.output ?? {};
    if (p.name === "excel_chart" && out.chart) step.chart = { title: out.chart.title, categories: out.chart.categories, series: out.chart.series };
    if (p.name === "excel_transform") Object.assign(step, { lines: out.log, draft: true });
    if (["excel_edit", "excel_format", "excel_sheets", "excel_lookup", "excel_pivot"].includes(p.name)) Object.assign(step, { lines: [out.label], draft: true });
    steps.push(step);
  }
  turns.push({ prompt: m.parts.map((x) => x.text).join(""), steps });
}

const cut = (rows) => rows.slice(0, ROWS).map((r) => r.map((c) => (c === null ? "" : c)));
const script = {
  recordedAt: raw.recordedAt,
  // 网站演示在对话之后「保存为新版本」：名字和应用的 derivedName(name, "编辑") 一样
  doc: { name: doc.name, sheets: before.sheets, sheet: before.sheet, versionName: doc.name.replace(/\.[^.]+$/, "").replace(/（[^）]*）$/, "") + "（编辑）.xlsx" },
  sheet: {
    before: cut(before.rows),
    after: cut(after.rows),
    /** [row, col] of changed cells in `after` (0-based, row 0 = sheet row 1) */
    changed: (after.diff?.changed ?? []).filter(([r]) => r < ROWS).map(([r, c]) => [r, c]),
    /** deleted rows shown as ghosts before display row `at` */
    removed: (after.diff?.removedRows ?? []).filter((x) => x.at < ROWS).map((x) => ({ at: x.at, cells: x.cells.map((c) => (c === null ? "" : c)) })),
    changedCount: after.diff?.changedCount ?? 0,
    removedCount: after.diff?.removedRowCount ?? 0,
  },
  turns,
};
writeFileSync(outPath, JSON.stringify(script, null, 2) + "\n");
console.log(`${turns.length} turns, ${turns.reduce((n, t) => n + t.steps.length, 0)} steps -> ${outPath}`);
