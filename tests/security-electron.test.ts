// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { renderMarkdown, sanitizeMarkdownHtml } from "../app/lib/sanitize-markdown";
import { childEnv, isAppUrl, isDevOverride, RENDERER_CSP } from "../electron/security-policy";

/** Every URL-bearing attribute left in the sanitized HTML. */
function urls(html: string): string[] {
  const doc = new DOMParser().parseFromString(`<body>${html}</body>`, "text/html");
  const out: string[] = [];
  for (const el of Array.from(doc.body.querySelectorAll("*"))) {
    for (const attr of ["src", "href", "xlink:href", "action", "formaction", "poster", "background", "srcset", "data"]) {
      const v = el.getAttribute(attr);
      if (v) out.push(`${el.tagName.toLowerCase()}[${attr}]=${v}`);
    }
  }
  return out;
}

describe("markdown sanitizer", () => {
  const bypasses = [
    `<input type="image" src="https://evil.test/a.png?d=secret">`,
    `<svg><image href="https://evil.test/a.png"></image></svg>`,
    `<svg><image xlink:href="https://evil.test/a.png"></image></svg>`,
    `<svg><filter id="f"><feImage href="https://evil.test/a.png"/></filter></svg>`,
    `<form action="https://evil.test/collect"><input name="d" value="secret"><button>ok</button></form>`,
    `<button formaction="https://evil.test/x">x</button>`,
    `<video poster="https://evil.test/p.png"></video>`,
    `<img srcset="https://evil.test/1.png 1x">`,
    `<table background="https://evil.test/bg.png"><tr><td>x</td></tr></table>`,
    `<object data="https://evil.test/o"></object>`,
    `<link rel="stylesheet" href="https://evil.test/s.css">`,
    `<div style="background:url(https://evil.test/bg.png)">x</div>`,
    `<iframe src="https://evil.test/"></iframe>`,
  ];
  for (const html of bypasses) {
    it(`loads nothing remote: ${html}`, () => {
      const out = sanitizeMarkdownHtml(html);
      expect(urls(out)).toEqual([]);
      expect(out).not.toMatch(/evil\.test/);
      expect(out).not.toMatch(/<(svg|image|feimage|form|button|video|object|link|iframe|style)\b/i);
    });
  }

  it("drops remote markdown images but keeps embedded ones", () => {
    const out = renderMarkdown("![x](https://evil.test/a.png?d=1) ![ok](data:image/png;base64,AAAA)");
    expect(out).not.toMatch(/evil\.test/);
    expect(out).toContain('src="data:image/png;base64,AAAA"');
    expect(out).toContain("[图片：x]");
  });

  it("keeps only http(s)/mailto/# links, opened in a new window", () => {
    const out = renderMarkdown("[a](https://ok.test/) [b](mailto:a@b.c) [c](#top) [d](javascript:alert(1)) [e](file:///etc/passwd) [f](/relative)");
    const doc = new DOMParser().parseFromString(out, "text/html");
    const hrefs = Array.from(doc.querySelectorAll("a")).map((a) => a.getAttribute("href"));
    expect(hrefs).toEqual(["https://ok.test/", "mailto:a@b.c", "#top", null, null, null]);
    for (const a of Array.from(doc.querySelectorAll("a"))) {
      expect(a.getAttribute("target")).toBe("_blank");
      expect(a.getAttribute("rel")).toBe("noopener noreferrer");
    }
  });

  it("keeps what markdown produces: headings, tables, task lists, code, lists", () => {
    const md = "# T\n\n- [x] done\n- [ ] todo\n\n|a|b|\n|:-:|-:|\n|1|2|\n\n```js\nx\n```\n\n3. three\n\n> q\n\n**b** *i* ~~d~~\n\n---";
    const out = renderMarkdown(md);
    for (const tag of ["<h1", "<table", "<th align=\"center\"", "<pre>", '<code class="language-js"', '<ol start="3"', "<blockquote", "<strong", "<em", "<del", "<hr"]) {
      expect(out).toContain(tag);
    }
    const doc = new DOMParser().parseFromString(out, "text/html");
    const boxes = Array.from(doc.querySelectorAll("input"));
    expect(boxes).toHaveLength(2);
    for (const b of boxes) {
      expect(b.getAttribute("type")).toBe("checkbox");
      expect(b.hasAttribute("disabled")).toBe(true);
    }
    expect(boxes[0]!.hasAttribute("checked")).toBe(true);
  });

  it("turns any input into a disabled checkbox and strips app classes / handlers", () => {
    const out = sanitizeMarkdownHtml(`<input type="text" value="x" name="n"><p class="fixed inset-0 z-50" onclick="alert(1)" data-x="1" id="root">p</p><code class="language-ts evil">c</code>`);
    expect(out).toContain('<input type="checkbox" disabled="">');
    expect(out).not.toMatch(/fixed|onclick|data-x|id=|evil/);
    expect(out).toContain('<code class="language-ts">');
  });
});

describe("electron security policy", () => {
  it("CSP locks down scripts, frames, forms and remote loads", () => {
    expect(RENDERER_CSP).toContain("default-src 'self'");
    expect(RENDERER_CSP).toContain("script-src 'self'");
    expect(RENDERER_CSP).not.toMatch(/unsafe-eval/);
    expect(RENDERER_CSP).toContain("object-src 'none'");
    expect(RENDERER_CSP).toContain("form-action 'none'");
    expect(RENDERER_CSP).toContain("base-uri 'none'");
    expect(RENDERER_CSP).toContain("connect-src 'self'");
  });

  it("isAppUrl matches the app origin only", () => {
    expect(isAppUrl("app://doc-studio/index.html#doc=1", "app://doc-studio/")).toBe(true);
    expect(isAppUrl("app://doc-studio", "app://doc-studio/")).toBe(true);
    expect(isAppUrl("app://other/", "app://doc-studio/")).toBe(false);
    expect(isAppUrl("https://doc-studio/", "app://doc-studio/")).toBe(false);
    expect(isAppUrl("http://localhost:5173/x", "http://localhost:5173")).toBe(true);
    expect(isAppUrl("http://localhost:5174/", "http://localhost:5173")).toBe(false);
    expect(isAppUrl("http://localhost:5173@evil.test/", "http://localhost:5173")).toBe(false);
    expect(isAppUrl("file:///etc/passwd", "app://doc-studio/")).toBe(false);
    expect(isAppUrl("", "app://doc-studio/")).toBe(false);
    expect(isAppUrl("not a url", "app://doc-studio/")).toBe(false);
  });

  it("dev overrides: DOC_STUDIO_* except the chart tweaks", () => {
    for (const k of ["DOC_STUDIO_DEV_URL", "DOC_STUDIO_UPDATE_URL", "DOC_STUDIO_HOME", "DOC_STUDIO_SUBSCRIPTIONS", "DOC_STUDIO_WORKSPACE", "DOC_STUDIO_OWLPIN_API", "DOC_STUDIO_SMOKE"]) {
      expect(isDevOverride(k)).toBe(true);
    }
    expect(isDevOverride("DOC_STUDIO_CHART_FONT")).toBe(false);
    expect(isDevOverride("PATH")).toBe(false);
  });

  it("packaged eve server env drops dev switches but keeps what main sets", () => {
    const parent = {
      PATH: "/bin",
      HOME: "/h",
      EVE_DEV: "1",
      VERCEL: "1",
      VERCEL_ENV: "preview",
      NODE_OPTIONS: "--require /tmp/x.js",
      DOC_STUDIO_OWLPIN_API: "https://evil.test",
      DOC_STUDIO_WORKSPACE: "/evil",
      DOC_STUDIO_CHART_FONT: "/f.ttf",
    };
    const packaged = childEnv(parent, { DOC_STUDIO_WORKSPACE: "/real" }, true);
    expect(packaged).toEqual({ PATH: "/bin", HOME: "/h", DOC_STUDIO_CHART_FONT: "/f.ttf", DOC_STUDIO_WORKSPACE: "/real" });
    const dev = childEnv(parent, { DOC_STUDIO_WORKSPACE: "/real" }, false);
    expect(dev.EVE_DEV).toBe("1");
    expect(dev.DOC_STUDIO_OWLPIN_API).toBe("https://evil.test");
    expect(dev.DOC_STUDIO_WORKSPACE).toBe("/real");
  });
});
