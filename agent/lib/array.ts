/**
 * Array helpers that are safe for very large inputs. Spreading an array into call arguments
 * (`push(...xs)`, `splice(i, n, ...xs)`, `Math.max(...xs)`) throws "Maximum call stack size
 * exceeded" past ~120k elements, which real sheets reach.
 */

/** `arr.push(...items)` without the argument-count limit. */
export function pushAll<T>(arr: T[], items: readonly T[]): T[] {
  for (let i = 0; i < items.length; i++) arr.push(items[i]!);
  return arr;
}

/** `arr.splice(start, deleteCount, ...items)` in place, without the argument-count limit. */
export function spliceAll<T>(arr: T[], start: number, deleteCount: number, items: readonly T[]): void {
  if (items.length < 4096) {
    arr.splice(start, deleteCount, ...items);
    return;
  }
  start = Math.min(start, arr.length); // same clamping as splice
  const tail = arr.slice(start + deleteCount);
  arr.length = start;
  pushAll(arr, items);
  pushAll(arr, tail);
}

export function minOf(nums: readonly number[]): number {
  let m = Infinity;
  for (const n of nums) if (n < m) m = n;
  return m;
}

export function maxOf(nums: readonly number[]): number {
  let m = -Infinity;
  for (const n of nums) if (n > m) m = n;
  return m;
}

/**
 * Shared collators. `localeCompare(b, locale, options)` builds a collator on every call and is
 * ~40x slower than reusing one when sorting large columns.
 */
const zh = new Intl.Collator("zh-Hans-CN");
const zhNumeric = new Intl.Collator("zh-Hans-CN", { numeric: true });
export const compareText = zh.compare;
export const compareTextNumeric = zhNumeric.compare;
