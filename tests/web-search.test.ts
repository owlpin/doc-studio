import { describe, expect, it } from "vitest";
import { searchSources } from "../app/lib/search-sources";

describe("searchSources", () => {
  it("reads Anthropic results (array of url/title)", () => {
    const out = [
      { type: "web_search_result", url: "https://a.example/1", title: "A", pageAge: null, encryptedContent: "x" },
      { type: "web_search_result", url: "https://a.example/1", title: "dup", pageAge: null, encryptedContent: "x" },
    ];
    expect(searchSources(out)).toEqual([{ url: "https://a.example/1", title: "A" }]);
  });

  it("reads nested OpenAI / Gemini sources and skips non-http urls", () => {
    const out = { action: { type: "search", query: "q" }, sources: [{ type: "url", url: "https://b.example" }, { uri: "https://c.example", title: "C" }, { url: "javascript:alert(1)" }] };
    expect(searchSources(out)).toEqual([{ url: "https://b.example", title: undefined }, { url: "https://c.example", title: "C" }]);
  });

  it("returns nothing for empty output", () => {
    expect(searchSources(undefined)).toEqual([]);
    expect(searchSources({ action: { query: "q" } })).toEqual([]);
  });
});
