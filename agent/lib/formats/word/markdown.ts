import type { Block, Para, Role, TableBlock, TextRun } from "./model";
import { parseInlineMarkup, splitCellParas, type Unit } from "./text";

/**
 * The restricted Markdown the model writes new content in: one paragraph per line;
 * `#`–`######` headings, `>` quotes, `-`/`*` bullets and `1.` numbered items (two spaces of
 * indent per level), pipe tables, and inline `**bold**` / `*italic*`.
 */
export function markdownToBlocks(markdown: string, prefix: string): Block[] {
  const lines = markdown.replace(/\r\n?/g, "\n").split("\n");
  const blocks: Block[] = [];
  let n = 0;
  const nextId = () => `${prefix}${n++}`;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]!;
    if (!line.trim()) continue;
    if (line.trim().startsWith("|")) {
      const rows: string[] = [];
      while (i < lines.length && lines[i]!.trim().startsWith("|")) rows.push(lines[i++]!.trim());
      i--;
      const table = tableBlock(rows, nextId());
      if (table) blocks.push(table);
      continue;
    }
    blocks.push(paragraph(line, nextId()));
  }
  return blocks;
}

/**
 * Bring ordinary Markdown (as a model writes it for a report) into the restricted form above:
 * code fences and horizontal rules dropped, images dropped, links and inline code kept as text,
 * headings shifted down `headingShift` levels (capped at 6), and `⟦⟧` (reserved for placeholders)
 * swapped for 【】 so new content never trips the placeholder check.
 */
export function toRestrictedMarkdown(markdown: string, { headingShift = 0 } = {}): string {
  const out: string[] = [];
  for (const raw of markdown.replace(/\r\n?/g, "\n").split("\n")) {
    let line = raw;
    if (/^\s*(```|~~~)/.test(line)) continue;
    if (/^\s*([-*_])(\s*\1){2,}\s*$/.test(line)) continue;
    line = line
      .replace(/!\[[^\]]*\]\([^)]*\)/g, "")
      .replace(/\[([^\]]+)\]\(([^)\s]+)\)/g, (_, text: string, url: string) => (text === url ? url : `${text}（${url}）`))
      .replace(/`([^`]+)`/g, "$1")
      .replace(/⟦/g, "【")
      .replace(/⟧/g, "】");
    const h = /^(\s*)(#{1,6})(\s+.*)$/.exec(line);
    if (h) line = `${"#".repeat(Math.min(6, h[2]!.length + headingShift))}${h[3]}`;
    out.push(line);
  }
  return out.join("\n");
}

function paragraph(line: string, id: string): Para {
  let text = line;
  let role: Role = "p";
  let list: Para["list"];
  const heading = /^\s*(#{1,6})\s+(.*)$/.exec(text);
  const quote = /^\s*>\s?(.*)$/.exec(text);
  const item = /^(\s*)([-*+]|\d+[.)、])\s+(.*)$/.exec(text);
  if (heading) {
    role = `h${heading[1]!.length}` as Role;
    text = heading[2]!;
  } else if (quote) {
    role = "quote";
    text = quote[1]!;
  } else if (item) {
    const indent = item[1]!.replace(/\t/g, "  ").length;
    list = { ordered: /\d/.test(item[2]!), level: Math.min(8, Math.floor(indent / 2)) };
    text = item[3]!;
  }
  return { type: "p", id, role, ...(list ? { list } : {}), runs: unitsToRuns(parseInlineMarkup(text.trim())) };
}

function splitRow(row: string): string[] {
  const cells: string[] = [];
  let cur = "";
  const body = row.replace(/^\|/, "").replace(/\|\s*$/, "");
  for (let i = 0; i < body.length; i++) {
    if (body[i] === "\\" && body[i + 1] === "|") {
      cur += "|";
      i++;
    } else if (body[i] === "|") {
      cells.push(cur.trim());
      cur = "";
    } else cur += body[i];
  }
  cells.push(cur.trim());
  return cells;
}

/** A Markdown table; undefined when it has no rows besides a separator (Word needs at least one row). */
function tableBlock(rows: string[], id: string): TableBlock | undefined {
  const parsed = rows.map(splitRow);
  // GFM: the delimiter row is the second line, and one dash per cell is enough (|-|:-:|).
  const isSep = (r: string[]) => r.every((c) => /^:?-+:?$/.test(c));
  const hasHeader = parsed.length > 1 && isSep(parsed[1]!);
  const data = hasHeader ? parsed.filter((_, i) => i !== 1) : parsed.length === 1 && isSep(parsed[0]!) ? [] : parsed;
  if (!data.length) return undefined;
  const cols = Math.max(1, ...data.map((r) => r.length));
  return {
    type: "table",
    id,
    rows: data.map((r, ri) => ({
      cells: Array.from({ length: cols }, (_, ci) => {
        const text = r[ci] ?? "";
        const header = hasHeader && ri === 0;
        return { paras: splitCellParas(text).map((t, k) => cellPara(t.trim(), `${id}.${ri}.${ci}.${k}`, header)) };
      }),
    })),
  };
}

export function cellPara(text: string, id: string, bold = false): Para {
  const units = parseInlineMarkup(text).map((u) => (bold && !u.inline ? { ...u, bold: true } : u));
  return { type: "p", id, role: "p", runs: unitsToRuns(units) };
}

/** Runs for new content (no original formatting to keep). */
export function unitsToRuns(units: Unit[]): TextRun[] {
  const runs: TextRun[] = [];
  for (const u of units) {
    if (u.inline) throw new Error(`新写入的内容不能包含占位符 ${u.s}：图片、脚注等对象只能保留在原段落中（可以移动原段落）。`);
    const m = { ...(u.bold ? { bold: true } : {}), ...(u.italic ? { italic: true } : {}) };
    const last = runs.at(-1);
    if (last && !!last.m.bold === !!u.bold && !!last.m.italic === !!u.italic) last.t += u.s;
    else runs.push({ t: u.s, m, ...(Object.keys(m).length ? { set: { ...m } } : {}) });
  }
  return runs;
}
