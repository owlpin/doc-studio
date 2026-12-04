/**
 * Lines of a wrapped cell, as Excel breaks them: at line breaks, then wherever the next character no
 * longer fits — after a space when the line has one (words stay whole), anywhere in CJK text.
 */
export function wrapLines(text: string, maxWidth: number, measure: (s: string) => number): string[] {
  const out: string[] = [];
  for (const para of text.split(/\r?\n/)) {
    let line = "";
    for (const ch of para) {
      const next = line + ch;
      if (!line || measure(next) <= maxWidth) {
        line = next;
        continue;
      }
      // Break after the last space when there is one (not when the overflowing character is a space).
      const space = ch === " " ? -1 : line.lastIndexOf(" ");
      if (space > 0) {
        out.push(line.slice(0, space));
        line = line.slice(space + 1) + ch;
      } else {
        out.push(line.trimEnd());
        line = ch === " " ? "" : ch;
      }
    }
    out.push(line);
  }
  return out;
}
