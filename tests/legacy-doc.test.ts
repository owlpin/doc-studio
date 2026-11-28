import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { readFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");
const { DocumentStore } = await import("../agent/lib/document-store");
const { formatForPath } = await import("../agent/lib/formats/registry");
const { readDocx } = await import("../agent/lib/formats/word/read");

// A real binary .doc needs a converter to make one; macOS has textutil.
const canMakeDoc = process.platform === "darwin" && existsSync("/usr/bin/textutil");

describe("legacy .doc import", () => {
  it("stored documents are never .doc", () => {
    expect(() => formatForPath("a.doc")).toThrow(/需要先转换/);
  });

  it.runIf(canMakeDoc)("converts a .doc to .docx on import and notes how", async () => {
    const html = path.join(dir, "通知.html");
    const { writeFile } = await import("node:fs/promises");
    await writeFile(html, "<html><head><meta charset=\"utf-8\"></head><body><p><b>关于放假的通知</b></p><p>各部门：</p><p>国庆节放假 7 天。</p><table border=\"1\"><tr><td>部门</td><td>值班人</td></tr><tr><td>行政部</td><td>张三</td></tr></table></body></html>");
    const doc = path.join(dir, "通知.doc");
    execFileSync("/usr/bin/textutil", ["-convert", "doc", html, "-output", doc]);
    expect((await readFile(doc)).subarray(0, 4).toString("hex")).toBe("d0cf11e0"); // OLE compound file

    const meta = await new DocumentStore().importFile(doc);
    expect(meta).toMatchObject({ name: "通知.docx", format: "word", ext: "docx" });
    expect(meta.source).toMatchObject({ kind: "import", originalPath: doc, convertedFrom: { ext: "doc" } });
    const method = (meta.source as { convertedFrom: { method: string } }).convertedFrom.method;
    expect(["libreoffice", "textutil"]).toContain(method);

    const word = await readDocx(new DocumentStore().filePath(meta));
    const text = word.blocks.map((b) => (b.type === "p" ? b.runs.map((r) => ("t" in r ? r.t : "")).join("") : "")).join("\n");
    expect(text).toContain("关于放假的通知");
    expect(text).toContain("国庆节放假 7 天。");
    const title = word.blocks[0]!;
    expect(title.type === "p" && title.runs.some((r) => "t" in r && r.m.bold)).toBe(true);
    if (method === "textutil") {
      // Through textutil's HTML, so the table survives (its own .docx writer would drop it).
      const table = word.blocks.find((b) => b.type === "table");
      expect(table?.type === "table" && table.rows.map((r) => r.cells.map((c) => c.paras.map((p) => p.runs.map((x) => ("t" in x ? x.t : "")).join("")).join("")))).toEqual([
        ["部门", "值班人"],
        ["行政部", "张三"],
      ]);
    }
  });

  it("a file that isn't really a .doc fails cleanly and leaves nothing behind", async () => {
    const bad = path.join(dir, "坏的.doc");
    const { writeFile } = await import("node:fs/promises");
    await writeFile(bad, "not a word file");
    const store = new DocumentStore();
    const before = (await store.list()).length;
    await expect(store.importFile(bad)).rejects.toThrow(/不是有效的 Word 文档/);
    expect((await store.list()).length).toBe(before);
  });

  it("a .docx saved with a .doc extension is imported as is", async () => {
    const { createDocx } = await import("../agent/lib/formats/word/create");
    const renamed = path.join(dir, "其实是docx.doc");
    await createDocx({ title: "标题", markdown: "正文", outPath: renamed });
    const meta = await new DocumentStore().importFile(renamed);
    expect(meta).toMatchObject({ name: "其实是docx.docx", ext: "docx", source: { convertedFrom: { method: "copy" } } });
    const word = await readDocx(new DocumentStore().filePath(meta));
    expect(word.blocks).toHaveLength(2);
  });
});

describe("htmlToBlocks", () => {
  it("keeps alignment, marks from tags and CSS classes, lists and tables", async () => {
    const { htmlToBlocks } = await import("../agent/lib/formats/word/html");
    const html = `<html><head><style type="text/css">
      p.p1 {text-align: center; font: 24.0px Times; color: #c00000}
      p.p2 {text-align: justify; color: #ffffff}
      span.s1 {font: bold 12.0px Times; color: #000000}
    </style></head><body>
      <p class="p1">标题<br>第二行</p>
      <p>普通 <b>加粗</b> <i>斜体</i> <span class="s1">类加粗</span></p>
      <ul><li>一<ul><li>一点一</li></ul></li><li>二</li></ul>
      <ol><li>第一步</li></ol>
      <table><tbody><tr><td><p class="p2">表头白字</p></td><td>B</td></tr><tr><td>C</td></tr></tbody></table>
      <h2>小节</h2>
    </body></html>`;
    const blocks = await htmlToBlocks(html);
    const text = (b: any) => b.runs.map((r: any) => r.t).join("");
    expect(blocks[0]).toMatchObject({ type: "p", align: "center" });
    expect(text(blocks[0])).toBe("标题\n第二行");
    expect((blocks[0] as any).runs[0].m.color).toBe("C00000");
    const marks = Object.fromEntries((blocks[1] as any).runs.map((r: any) => [r.t.trim(), r.m]));
    expect(marks["加粗"]).toEqual({ bold: true });
    expect(marks["斜体"]).toEqual({ italic: true });
    expect(marks["类加粗"]).toEqual({ bold: true }); // black is the default colour
    expect(blocks.slice(2, 6).map((b: any) => [text(b), b.list])).toEqual([
      ["一", { ordered: false, level: 0 }],
      ["一点一", { ordered: false, level: 1 }],
      ["二", { ordered: false, level: 0 }],
      ["第一步", { ordered: true, level: 0 }],
    ]);
    const table = blocks[6] as any;
    expect(table.type).toBe("table");
    expect(table.rows.map((r: any) => r.cells.length)).toEqual([2, 2]); // short row padded
    expect(table.rows[0].cells[0].paras[0].runs[0]).toMatchObject({ t: "表头白字", m: {} }); // white text made readable
    expect(blocks[7]).toMatchObject({ type: "p", role: "h2" });
  });
});
