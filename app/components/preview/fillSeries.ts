/**
 * Fill-handle series, the way Excel's AutoFill extends what is selected: given the source values along
 * the fill direction (one column when dragging down / up, one row when dragging right / left), the value
 * at any position of that line. Positions count from the first source cell: negative before it (dragging
 * up or left), `src.length` and beyond after it.
 *
 * - numbers: one is copied (as Excel does without Ctrl); two or more continue their linear trend
 *   (1, 2 → 3, 4; 10, 8 → 6, 4)
 * - dates (yyyy-mm-dd): one counts on by days; two or more keep their step in days, or in months when
 *   they fall on the same day of the month (01-31, 02-28 is not; 01-15, 02-15 is)
 * - text ending in a number (第1组, A-001): one counts on by 1; several with the same text keep their step
 * - weekdays and months (星期一, 周三, 一月, Mon, January): continue around the list
 *
 * null when the line is something else (mixed kinds, blanks, plain text, a formula): it is copied.
 */
import type { Cell } from "@/lib/bridge";

export type Series = (k: number) => Cell;

const LISTS: string[][] = [
  ["星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"],
  ["周一", "周二", "周三", "周四", "周五", "周六", "周日"],
  ["一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"],
  ["第一季度", "第二季度", "第三季度", "第四季度"],
  ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"],
  ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"],
  ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"],
  ["January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"],
];

const DATE_RE = /^(\d{4})-(\d{2})-(\d{2})$/;
const TEXT_NUM_RE = /^(.*?)(\d+)(\D*)$/;

/** A step that is the same between every pair of neighbours, or null. */
function constantStep(xs: number[]): number | null {
  const d = xs[1]! - xs[0]!;
  for (let i = 2; i < xs.length; i++) if (xs[i]! - xs[i - 1]! !== d) return null;
  return d;
}

/** Floating-point noise off (0.1 + 0.2 → 0.3), as Excel shows it. */
const tidy = (x: number) => Number(x.toPrecision(15));

function numberSeries(xs: number[]): Series {
  // Least-squares line through (i, xs[i]): Excel's linear trend; exact for an arithmetic sequence.
  const n = xs.length;
  const mx = (n - 1) / 2;
  const my = xs.reduce((a, b) => a + b, 0) / n;
  let num = 0;
  let den = 0;
  xs.forEach((y, i) => {
    num += (i - mx) * (y - my);
    den += (i - mx) ** 2;
  });
  const slope = num / den;
  return (k) => tidy(my + slope * (k - mx));
}

const pad = (n: number, w = 2) => String(n).padStart(w, "0");

function dateSeries(src: string[]): Series | null {
  const ds = src.map((s) => DATE_RE.exec(s)!).map((m) => ({ y: Number(m[1]), m: Number(m[2]), d: Number(m[3]) }));
  // Day numbers in UTC: no daylight-saving hours in the differences.
  const days = ds.map(({ y, m, d }) => Date.UTC(y, m - 1, d) / 86_400_000);
  const fromDays = (x: number) => {
    const t = new Date(x * 86_400_000);
    return `${t.getUTCFullYear()}-${pad(t.getUTCMonth() + 1)}-${pad(t.getUTCDate())}`;
  };
  if (ds.length === 1) return (k) => fromDays(days[0]! + k);
  const months = ds.map(({ y, m }) => y * 12 + m - 1);
  const monthStep = ds.every((x) => x.d === ds[0]!.d) ? constantStep(months) : null;
  if (monthStep) {
    return (k) => {
      const total = months[0]! + monthStep * k;
      const y = Math.floor(total / 12);
      const m = total - y * 12;
      // A day the month doesn't have (31 in April) becomes its last day, as in Excel.
      const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
      return `${y}-${pad(m + 1)}-${pad(Math.min(ds[0]!.d, last))}`;
    };
  }
  const step = constantStep(days);
  return step === null ? null : (k) => fromDays(days[0]! + step * k);
}

function textNumberSeries(src: string[]): Series | null {
  const ms = src.map((s) => TEXT_NUM_RE.exec(s));
  if (ms.some((m) => !m)) return null;
  const [, prefix, digits, suffix] = ms[0]!;
  if (ms.some((m) => m![1] !== prefix || m![3] !== suffix)) return null;
  const xs = ms.map((m) => Number(m![2]));
  const step = xs.length === 1 ? 1 : constantStep(xs);
  if (step === null) return null;
  // Leading zeros are kept (001 → 002).
  const width = digits!.startsWith("0") ? digits!.length : 1;
  return (k) => `${prefix}${String(Math.abs(xs[0]! + step * k)).padStart(width, "0")}${suffix}`;
}

function listSeries(src: string[]): Series | null {
  for (const list of LISTS) {
    const idx = src.map((s) => list.indexOf(s));
    if (idx.some((i) => i < 0)) continue;
    const len = list.length;
    // Steps around the list (周日 → 周一 is one step on).
    const steps = idx.slice(1).map((x, i) => (((x - idx[i]!) % len) + len) % len);
    const step = steps.length ? steps[0]! : 1;
    if (steps.some((s) => s !== step)) return null;
    return (k) => list[(((idx[0]! + step * k) % len) + len) % len]!;
  }
  return null;
}

export function fillSeries(src: Cell[]): Series | null {
  if (!src.length || src.some((v) => v === null || v === "")) return null;
  if (src.every((v) => typeof v === "number")) return src.length > 1 ? numberSeries(src as number[]) : null;
  if (!src.every((v) => typeof v === "string")) return null;
  const strs = src as string[];
  if (strs.every((s) => DATE_RE.test(s))) return dateSeries(strs);
  return listSeries(strs) ?? textNumberSeries(strs);
}
