/** Source links in a web_search result; the shape differs by provider (Anthropic, OpenAI, Gemini). */
export function searchSources(out: unknown, limit = 10): { url: string; title?: string }[] {
  const found = new Map<string, string | undefined>();
  const walk = (v: unknown, depth: number) => {
    if (found.size >= limit || depth > 6 || !v || typeof v !== "object") return;
    if (Array.isArray(v)) return v.forEach((x) => walk(x, depth + 1));
    const o = v as Record<string, unknown>;
    const url = typeof o.url === "string" ? o.url : typeof o.uri === "string" ? o.uri : undefined;
    if (url && /^https?:\/\//.test(url)) {
      if (!found.has(url)) found.set(url, typeof o.title === "string" && o.title ? o.title : undefined);
      return;
    }
    Object.values(o).forEach((x) => walk(x, depth + 1));
  };
  walk(out, 0);
  return [...found].map(([url, title]) => ({ url, title }));
}
