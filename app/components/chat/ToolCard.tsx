import { AlertTriangle, CheckCircle2, ChevronRight, Download, ExternalLink, Loader2, Wrench, XCircle } from "lucide-react";
import type { ReactNode } from "react";
import type { ChartData } from "../../../agent/lib/chart-spec";
import { LazyChart } from "@/components/chart/LazyChart";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { useDocActions } from "@/hooks/useDocActions";
import { searchSources } from "@/lib/search-sources";
import { RUNNING_TOOL_STATES as RUNNING } from "@/lib/turn-activity";
import { cn } from "@/lib/utils";

export type ToolPart = {
  callId: string;
  name: string;
  kind?: string;
  label?: string;
  state: string;
  output?: unknown;
  error?: unknown;
};

const FAILED = new Set(["failed", "rejected", "cancelled"]);
const SKILL_LABEL: Record<string, string> = {
  "excel-analysis": "表格分析",
  "data-cleaning": "数据清洗",
  "report-writing": "报告撰写",
  "word-editing": "文档编辑",
  "word-writing": "文档写作",
};

/** eve labels skill loads in English ("Loaded skill data-cleaning"); show them in Chinese. */
function displayLabel(part: ToolPart): string {
  const skill = /^(?:Load(?:ed|ing)?|Use[ds]?) skill[:\s]+(.+)$/i.exec(part.label ?? "")?.[1]?.trim();
  if (part.kind === "skill" || skill) {
    const name = skill ?? part.name;
    return `加载技能：${SKILL_LABEL[name] ?? name}`;
  }
  if (part.name === "web_search") {
    // eve labels searches "Search <query>".
    const query = /^Search\b[:\s]*(.*)$/i.exec(part.label ?? "")?.[1]?.trim();
    return query ? `联网搜索：${query}` : "联网搜索";
  }
  return part.label ?? part.name;
}

const STATE_LABEL: Record<string, string> = {
  streaming: "准备中",
  requested: "等待中",
  running: "执行中",
  blocked: "等待中",
  approval: "待审批",
  completed: "完成",
  failed: "失败",
  rejected: "已拒绝",
  cancelled: "已取消",
};

type Out = Record<string, any>;

/** A tool call in the transcript; rich bodies per tool once the call completes. */
export function ToolCard({ part }: { part: ToolPart }) {
  const running = RUNNING.has(part.state);
  const failed = FAILED.has(part.state);
  const out = (part.state === "completed" ? part.output : undefined) as Out | undefined;
  const body = out ? <ToolBody name={part.name} out={out} /> : null;

  const header = (
    <>
      <Wrench className="size-3.5 shrink-0 text-muted-foreground" />
      <span className="truncate font-medium">{displayLabel(part)}</span>
      <Badge variant="outline" className="ml-auto shrink-0 gap-1 font-normal">
        {running && <Loader2 className="size-3 animate-spin" />}
        {part.state === "completed" && <CheckCircle2 className="size-3 text-emerald-500" />}
        {failed && <XCircle className="size-3 text-destructive" />}
        {STATE_LABEL[part.state] ?? part.state}
      </Badge>
    </>
  );

  const errorText = failed && part.error ? errorMessage(part.error) : null;
  const shell = cn("rounded-lg border bg-muted/30 text-xs", failed && "border-destructive/40");

  if (!body && !errorText) return <div className={cn(shell, "flex items-center gap-2 px-2.5 py-1.5")}>{header}</div>;
  return (
    <details className={cn(shell, "group")} open={["excel_chart", "excel_transform", "excel_edit", "excel_format", "excel_sheets", "excel_lookup", "excel_pivot", "word_edit", "word_format"].includes(part.name)}>
      <summary className="flex cursor-pointer list-none items-center gap-2 px-2.5 py-1.5 select-none">
        <ChevronRight className="size-3 shrink-0 transition-transform group-open:rotate-90" />
        {header}
      </summary>
      <div className="border-t px-2.5 py-2">{errorText ? <p className="text-destructive">{errorText}</p> : body}</div>
    </details>
  );
}

function ToolBody({ name, out }: { name: string; out: Out }): ReactNode {
  switch (name) {
    case "excel_inspect":
      return (
        <ul className="space-y-0.5">
          {(out.sheets as Out[]).map((s) => (
            <li key={s.name}>
              <span className="font-medium">{s.name}</span>：{s.dataRows} 行 × {s.columns.length} 列，表头第 {s.headerRow} 行
              {s.formulaCount ? `，${s.formulaCount} 个公式` : ""}
            </li>
          ))}
        </ul>
      );
    case "excel_query":
      return (
        <>
          <MiniTable columns={out.columns} rows={out.rows} />
          <p className="mt-1 text-muted-foreground">
            共 {out.totalRows} 行{out.truncated ? `，显示前 ${out.rows.length} 行` : ""}
          </p>
        </>
      );
    case "excel_read_range":
      return <MiniTable columns={["", ...out.columns]} rows={(out.rows as unknown[][]).map((r, i) => [out.firstRow + i, ...r])} />;
    case "excel_transform":
      return (
        <div className="space-y-2">
          <ul className="list-disc space-y-0.5 pl-4">
            {(out.log as string[]).map((l, i) => (
              <li key={i}>{l}</li>
            ))}
          </ul>
          {(out.warnings as string[]).map((w, i) => (
            <p key={i} className="flex items-start gap-1 text-amber-600 dark:text-amber-400">
              <AlertTriangle className="mt-0.5 size-3 shrink-0" /> {w}
            </p>
          ))}
          <DraftResult docId={out.docId} name={out.name} status={out.status} changes={out.changes} />
        </div>
      );
    case "word_edit":
    case "word_format":
      return (
        <div className="space-y-2">
          <ul className="list-disc space-y-0.5 pl-4">
            {(out.log as string[]).slice(0, 12).map((l, i) => (
              <li key={i}>{l}</li>
            ))}
            {(out.log as string[]).length > 12 && <li className="text-muted-foreground">等 {(out.log as string[]).length} 项</li>}
          </ul>
          <DraftResult docId={out.docId} name={out.name} status={out.status} changes={out.changes} />
        </div>
      );
    case "excel_edit":
    case "excel_format":
    case "excel_sheets":
    case "excel_lookup":
    case "excel_pivot":
    case "recipe_apply":
      return (
        <div className="space-y-2">
          <p>{out.label}</p>
          <DraftResult docId={out.docId} name={out.name} status={out.status} changes={out.changes} />
        </div>
      );
    case "recipe_apply_many":
      return <BatchResults results={out.results as BatchRow[]} />;
    case "excel_save_version":
    case "word_save_version":
      return (
        <div className="space-y-2">
          {(out.warnings as string[]).map((w, i) => (
            <p key={i} className="flex items-start gap-1 text-amber-600 dark:text-amber-400">
              <AlertTriangle className="mt-0.5 size-3 shrink-0" /> {w}
            </p>
          ))}
          <DocResult docId={out.newDocId} name={out.name} extra={`${(out.changes as string[]).length} 项修改`} />
        </div>
      );
    case "excel_write":
      // Split into files: one row per file; otherwise the workbook and what each sheet holds.
      if (out.files)
        return (
          <div className="space-y-1">
            {(out.files as { docId: string; name: string; rows: number }[]).map((f) => (
              <DocResult key={f.docId} docId={f.docId} name={f.name} extra={`${f.rows} 行`} />
            ))}
          </div>
        );
      return (
        <div className="space-y-2">
          <ul className="list-disc space-y-0.5 pl-4">
            {(out.sheets as string[]).map((s, i) => (
              <li key={i}>{s}</li>
            ))}
          </ul>
          <DocResult docId={out.newDocId} name={out.name} />
        </div>
      );
    case "excel_chart":
      return (
        <div className="space-y-2">
          <LazyChart chart={out.chart as ChartData} />
          {out.newDocId && <DocResult docId={out.newDocId} name={out.name} extra={`图表在「${out.chartSheet}」`} />}
        </div>
      );
    case "report_generate":
      return (
        <div className="space-y-2">
          <DocResult docId={out.docId} name={out.name} extra={`${(out.charts as unknown[]).length} 张图表`} />
          {out.workbookDocId && <DocResult docId={out.workbookDocId} name="含「报告」工作表的工作簿" />}
          {/* Interactive versions of the charts in the Word report. */}
          {out.format === "docx" && (out.charts as ChartData[]).map((c, i) => <LazyChart key={i} chart={c} />)}
        </div>
      );
    case "word_inspect":
      return (
        <p className="text-muted-foreground">
          约 {out.stats.words} 字，{out.stats.paragraphs} 个段落
          {out.stats.tables ? `，${out.stats.tables} 个表格` : ""}
          {out.stats.images ? `，${out.stats.images} 张图片` : ""}
          {out.outline.length ? `，${out.outline.length} 个标题` : ""}
        </p>
      );
    case "word_search":
      return (
        <ul className="space-y-0.5">
          {(out.matches as Out[]).slice(0, 20).map((m, i) => (
            <li key={i} className="truncate">
              <span className="text-muted-foreground">{m.id}</span> {m.snippet}
            </li>
          ))}
          {!out.total && <li className="text-muted-foreground">没有找到</li>}
        </ul>
      );
    case "word_create":
      return <DocResult docId={out.newDocId} name={out.name} extra={`约 ${out.words} 字`} />;
    case "doc_list":
      return <p className="text-muted-foreground">工作区共 {(out.docs as unknown[]).length} 个文档</p>;
    case "web_search": {
      const sources = searchSources(out);
      if (!sources.length) return null;
      return (
        <ul className="space-y-0.5">
          {sources.map((s) => (
            <li key={s.url} className="truncate">
              <a href={s.url} target="_blank" rel="noreferrer" className="text-primary hover:underline" title={s.url}>
                {s.title || s.url}
              </a>
            </li>
          ))}
        </ul>
      );
    }
    default:
      return null;
  }
}

type Changes =
  | { cells: number; addedRows: number; removedRows: number; addedCols: number; removedCols: number }
  | { rewritten: number; formatted: number; inserted: number; deleted: number; moved: number };

function changeParts(c: Changes): string[] {
  const parts =
    "rewritten" in c
      ? [
          c.rewritten && `改写 ${c.rewritten} 处`,
          c.inserted && `+${c.inserted} 段`,
          c.deleted && `−${c.deleted} 段`,
          c.moved && `移动 ${c.moved} 段`,
          c.formatted && `格式 ${c.formatted} 处`,
        ]
      : [
          c.cells && `修改 ${c.cells} 格`,
          c.addedRows && `+${c.addedRows} 行`,
          c.removedRows && `−${c.removedRows} 行`,
          c.addedCols && `+${c.addedCols} 列`,
          c.removedCols && `−${c.removedCols} 列`,
        ];
  return parts.filter((x): x is string => Boolean(x));
}

/** Where an agent edit went: the document's draft, waiting for review or already applied. */
function DraftResult({ docId, name, status, changes }: { docId: string; name: string; status: "pending" | "applied"; changes: Changes }) {
  const { openDoc } = useDocActions();
  const parts = changeParts(changes);
  return (
    <div className="flex items-center gap-2 rounded-md border bg-background px-2 py-1.5">
      <span
        className={cn(
          "shrink-0 rounded px-1.5 py-0.5 text-[11px]",
          status === "pending" ? "bg-amber-500/15 text-amber-700 dark:text-amber-400" : "bg-sky-500/15 text-sky-700 dark:text-sky-300",
        )}
      >
        {status === "pending" ? "待确认" : "已应用到草稿"}
      </span>
      <span className="truncate font-medium">{name}</span>
      {parts.length > 0 && <span className="shrink-0 text-muted-foreground">{parts.join("，")}</span>}
      <Button variant="ghost" size="xs" className="ml-auto" onClick={() => openDoc(docId)}>
        <ExternalLink /> 查看
      </Button>
    </div>
  );
}

type BatchRow = { docId: string; name: string; ok: boolean; status?: "applied" | "pending"; saved?: { docId: string; name: string }; notes: string[]; error?: string };

/** One line per document of a batch recipe run: open it to review, or why it was skipped. */
export function BatchResults({ results }: { results: BatchRow[] }) {
  const { openDoc } = useDocActions();
  return (
    <ul className="space-y-1">
      {results.map((r) => (
        <li key={r.docId} className="flex items-center gap-2 rounded-md border bg-background px-2 py-1">
          <span className={cn("size-1.5 shrink-0 rounded-full", !r.ok ? "bg-muted-foreground/40" : r.status === "pending" && !r.saved ? "bg-amber-500" : "bg-emerald-500")} />
          <span className="min-w-0 flex-1 truncate" title={[r.error, ...r.notes].filter(Boolean).join("；")}>
            <span className="font-medium">{r.saved?.name ?? r.name}</span>
            <span className="text-muted-foreground">
              {" · "}
              {!r.ok ? r.error : r.saved ? "已保存" : r.status === "pending" ? "待确认" : "已应用到草稿"}
            </span>
          </span>
          {r.ok && (
            <Button variant="ghost" size="xs" onClick={() => openDoc(r.saved?.docId ?? r.docId)}>
              <ExternalLink /> 打开
            </Button>
          )}
        </li>
      ))}
    </ul>
  );
}

function DocResult({ docId, name, extra }: { docId: string; name: string; extra?: string }) {
  const { openDoc, saveDoc } = useDocActions();
  return (
    <div className="flex items-center gap-2 rounded-md border bg-background px-2 py-1.5">
      <span className="truncate font-medium">{name}</span>
      {extra && <span className="shrink-0 text-muted-foreground">{extra}</span>}
      <Button variant="ghost" size="xs" className="ml-auto" onClick={() => openDoc(docId)}>
        <ExternalLink /> 打开
      </Button>
      <Button variant="ghost" size="xs" onClick={() => saveDoc(docId)}>
        <Download /> 另存为
      </Button>
    </div>
  );
}

function MiniTable({ columns, rows }: { columns: string[]; rows: unknown[][] }) {
  const shown = rows.slice(0, 50);
  return (
    <div className="max-h-72 overflow-auto rounded-md border bg-background">
      <table className="w-full border-collapse text-[11px]">
        <thead className="sticky top-0 bg-muted">
          <tr>
            {columns.map((c, i) => (
              <th key={i} className="border-b px-2 py-1 text-left font-medium whitespace-nowrap">
                {c}
              </th>
            ))}
          </tr>
        </thead>
        <tbody>
          {shown.map((r, i) => (
            <tr key={i} className="odd:bg-muted/30">
              {columns.map((_, j) => {
                const v = r[j];
                return (
                  <td key={j} className={cn("px-2 py-0.5 whitespace-nowrap", typeof v === "number" && "text-right tabular-nums")}>
                    {v === null || v === undefined ? "" : typeof v === "number" ? v.toLocaleString() : String(v)}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
}

function errorMessage(e: unknown): string {
  if (typeof e === "string") return e;
  if (e && typeof e === "object" && "message" in e) return String((e as { message: unknown }).message);
  return JSON.stringify(e);
}
