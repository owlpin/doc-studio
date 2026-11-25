/** Strip one leading markdown marker ("# ", "> ", "- ", "* ", "1. ") but keep a leading minus sign. */
export function stripMarkdownMarker(line: string): string {
  let t = line.trim();
  for (let prev = ""; prev !== t; ) {
    prev = t;
    t = t.replace(/^(?:#{1,6}|>|[-*+]|\d+[.)])\s+/, "");
  }
  return t.replace(/\*\*(.+?)\*\*/g, "$1");
}
