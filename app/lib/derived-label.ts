/**
 * How a derived file reads under its original: the original's name is already on the row above, so
 * the child shows only what tells it apart ("20241101_导出（含报告）.xlsx" under "20241101_导出.xlsx"
 * → "含报告"), plus when it was made.
 */

const stem = (name: string) => name.replace(/\.[A-Za-z0-9]{1,5}$/, "");

/** `name` without the part it shares with `parentName` (and the extension); the full name when that leaves nothing. */
export function shortDerivedName(name: string, parentName: string): string {
  const own = stem(name);
  const parent = stem(parentName);
  if (!parent || !own.startsWith(parent)) return name;
  let rest = own.slice(parent.length).trim();
  // A bracketed suffix loses its brackets: "（含报告）" → "含报告".
  const bracketed = /^[（(【\[](.*)[）)】\]]$/u.exec(rest);
  if (bracketed) rest = bracketed[1]!.trim();
  rest = rest.replace(/^[\s_\-–—·.]+/u, "").trim();
  return rest || name;
}

/** The summary without a leading repeat of the type tag ("报告：…" next to the tag 报告 → "…"). */
export function stripKindPrefix(summary: string, kind: string | undefined): string {
  if (!kind) return summary;
  const rest = summary.replace(new RegExp(`^${kind}\\s*[：:]\\s*`, "u"), "");
  return rest || summary;
}

/** When a derived file was made: "今天 14:32", "12月1日 09:05". */
export function derivedTime(iso: string | undefined, now = new Date()): string {
  if (!iso) return "";
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return "";
  const hm = `${String(d.getHours()).padStart(2, "0")}:${String(d.getMinutes()).padStart(2, "0")}`;
  if (d.toDateString() === now.toDateString()) return `今天 ${hm}`;
  const day = `${d.getMonth() + 1}月${d.getDate()}日`;
  return d.getFullYear() === now.getFullYear() ? `${day} ${hm}` : `${d.getFullYear()}年${day}`;
}

/**
 * A name split so its end stays visible when the row is too narrow ("WL4AnS7O…（编辑）.xlsx"): the
 * head truncates, the tail (a bracketed suffix and the extension, or the last few characters) doesn't.
 */
export function splitNameTail(name: string): [head: string, tail: string] {
  if ([...name].length <= 16) return [name, ""];
  const m = /^(.+?)((?:[（(【\[][^（(【\[]*[）)】\]])?\.[A-Za-z0-9]{1,5})$/u.exec(name);
  if (!m) return [name, ""];
  let [, head, tail] = m as unknown as [string, string, string];
  if (!/^[（(【\[]/u.test(tail)) {
    // No suffix: keep the stem's last characters with the extension.
    const chars = [...head];
    const keep = Math.min(4, chars.length - 1);
    tail = chars.slice(chars.length - keep).join("") + tail;
    head = chars.slice(0, chars.length - keep).join("");
  }
  // A tail that is most of the name gains nothing from the split.
  if ([...tail].length > 14) return [name, ""];
  return [head, tail];
}

/**
 * Derived files that are another version of their source (an old 保存为新版本, a copy, an edit made in
 * Excel/Word and imported back): comparing them with the source shows what changed. Everything else the
 * AI makes (reports, summaries, split or merged files, new documents) is a new file, not an edit of its
 * source: nothing to compare. A list of the version kinds, so new AI tools stay out by default.
 */
const VERSION_TOOLS = new Set(["draft", "version", "copy", "client"]);

type CompareDoc = { id: string; format: string; source: { kind: string; tool?: string; parentIds?: string[] } };

/** The source `doc` can be compared with (a Word/Excel version still in the list), if any. */
export function compareParent(doc: CompareDoc, docs: readonly Pick<CompareDoc, "id" | "format">[]): string | undefined {
  if (doc.source.kind !== "derived" || !VERSION_TOOLS.has(doc.source.tool ?? "")) return undefined;
  if (doc.format !== "word" && doc.format !== "excel") return undefined;
  return doc.source.parentIds?.find((id) => docs.some((d) => d.id === id && d.format === doc.format));
}
