import path from "node:path";
import { afterEach, describe, expect, it } from "vitest";
import { makeSalesXlsx, makeSampleDocx, tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { regexProblem, compileSafeRegex, assertRegexInput, MAX_REGEX_INPUT, MAX_REGEX_LENGTH } = await import("../agent/lib/safe-regex");
const { makeRegex } = await import("../agent/lib/drafts/word-engine");
const { transformOpSchema } = await import("../agent/lib/formats/excel/schemas");
const { COM_SCRIPT } = await import("../agent/lib/formats/word/legacy");
const { owlpinApiBase, OWLPIN_DEFAULT_API } = await import("../agent/lib/owlpin");
const { DocumentStore, safeDocName, derivedName, MAX_NAME_STEM } = await import("../agent/lib/document-store");
const { drafts } = await import("../agent/lib/excel-context");
const { wordDrafts } = await import("../agent/lib/word-context");
const { toOps, MAX_INSERTED_CELLS } = await import("../agent/tools/excel_edit");
const excelEdit = (await import("../agent/tools/excel_edit")).default as any;

const ctxFor = (clientContext?: object) =>
  ({
    abortSignal: new AbortController().signal,
    session: { id: "s_test" },
    messages: clientContext ? [{ role: "user", content: `Client context:\n${JSON.stringify(clientContext)}` }, { role: "user", content: "改一下" }] : [],
  }) as any;

async function importSales(name: string) {
  const src = path.join(dir, name);
  await makeSalesXlsx(src);
  return new DocumentStore().importFile(src);
}

async function importDocx(name: string) {
  const src = path.join(dir, name);
  await makeSampleDocx(src);
  return new DocumentStore().importFile(src);
}

describe("safe regex", () => {
  it("accepts ordinary patterns", () => {
    for (const p of ["\\d+", "第[一二三四五六七八九十]+章", "(\\d{4})-(\\d{2})", "(?:ab|cd)+", "(\\d|,)+", "^\\s*$x", "[(+*]+", "a{2,5}b", "(a+)?", "(?<year>\\d{4})", "colou?r",
      // Amounts, IP addresses, times: counts of fixed or small size inside a group repeated a few times.
      "\\d{1,3}(,\\d{3})*(\\.\\d+)?", "^(\\d{1,3}\\.){3}\\d{1,3}$", "(\\d{2}:){2}\\d{2}", ".*a.*b", "(北京|北海)+", "[^]+x"])
      expect(regexProblem(p), p).toBeUndefined();
  });

  it("rejects catastrophic shapes and backreferences", () => {
    for (const p of ["(a+)+", "(a*)*", "(a|a)+", "(.*a){20}", "(a|aa)*$", "((ab)*)+", "(x+x+)+y", "(.|\\s)*", "(\\w+\\s?)*$", "(a)\\1", "(?<n>a)\\k<n>", "(a?){3,}",
      // Alternatives that overlap without being spelled alike, [^] (any character, not an open class),
      // wildcards side by side, many repeats of a bounded group.
      "(\\w|\\d)+$", "(a|A)+$", "([a-z]|[a-m])+$", "(\\s| )+$", "[^](a+)+b]", ".*.*.*x", "(a{1,9}){10}", "(.*a){3}"])
      expect(regexProblem(p), p).toMatch(/正则过于复杂/);
  });

  it("caps pattern length and input length", () => {
    expect(regexProblem("a".repeat(MAX_REGEX_LENGTH + 1))).toMatch(/正则过长/);
    expect(() => compileSafeRegex("(a+)+$")).toThrow(/正则过于复杂/);
    expect(() => compileSafeRegex("(")).toThrow(/正则表达式无效/);
    expect(() => assertRegexInput("x".repeat(MAX_REGEX_INPUT + 1))).toThrow(/超过/);
    expect(() => assertRegexInput("x".repeat(100))).not.toThrow();
  });

  it("is enforced by Word find/replace and Excel transform replace", () => {
    expect(() => makeRegex("(a+)+", true)).toThrow(/正则过于复杂/);
    // Literal text is escaped first, so it's never rejected.
    expect(() => makeRegex("(a+)+", false)).not.toThrow();
    const bad = transformOpSchema.safeParse({ op: "replace", find: "(a|a)*b", replaceWith: "", regex: true });
    expect(bad.success).toBe(false);
    expect(JSON.stringify(bad.error?.issues)).toMatch(/正则过于复杂/);
    expect(transformOpSchema.safeParse({ op: "replace", find: "\\s+", replaceWith: " ", regex: true }).success).toBe(true);
  });
});

describe("excel_edit limits", () => {
  it("caps the cells shifted by inserted rows and columns", () => {
    expect(() => toOps("S", [{ type: "insertRows", before: 1, count: 10_000 }], { rows: 10, cols: 300 })).toThrow(/插入的行列太多/);
    expect(() => toOps("S", [{ type: "insertColumns", before: "A", count: 200 }], { rows: MAX_INSERTED_CELLS / 100, cols: 5 })).toThrow(/插入的行列太多/);
    expect(toOps("S", [{ type: "insertRows", before: 1, count: 100 }], { rows: 10, cols: 10 })).toHaveLength(1);
  });

  it("caps the number of actions", () => {
    const actions = Array.from({ length: 101 }, () => ({ type: "clear", range: "A1" }));
    expect(excelEdit.inputSchema.safeParse({ docId: "d_abcdef", sheet: "S", actions }).success).toBe(false);
  });
});

describe("legacy .doc conversion through COM", () => {
  it("force-disables macros before opening, and skips an app that can't", () => {
    const security = COM_SCRIPT.indexOf("$app.AutomationSecurity = 3");
    const open = COM_SCRIPT.indexOf("Documents.Open(");
    expect(security).toBeGreaterThan(0);
    expect(open).toBeGreaterThan(security);
    // The failure branch of setting AutomationSecurity moves on to the next app.
    expect(COM_SCRIPT.slice(security, open)).toMatch(/catch \{[\s\S]*?continue/);
    expect(COM_SCRIPT).toContain("UpdateLinksAtOpen = $false");
    // FileName, ConfirmConversions=$false, ReadOnly=$true, AddToRecentFiles=$false
    expect(COM_SCRIPT).toContain("Documents.Open($src, $false, $true, $false)");
  });
});

describe("DOC_STUDIO_OWLPIN_API override", () => {
  const saved = process.env.DOC_STUDIO_OWLPIN_API;
  afterEach(() => {
    if (saved === undefined) delete process.env.DOC_STUDIO_OWLPIN_API;
    else process.env.DOC_STUDIO_OWLPIN_API = saved;
  });
  const base = (v: string | undefined) => {
    if (v === undefined) delete process.env.DOC_STUDIO_OWLPIN_API;
    else process.env.DOC_STUDIO_OWLPIN_API = v;
    return owlpinApiBase();
  };

  it("honours https and local http", () => {
    expect(base(undefined)).toBe(OWLPIN_DEFAULT_API);
    expect(base("https://gw.example.cn/")).toBe("https://gw.example.cn");
    expect(base("http://localhost:3100")).toBe("http://localhost:3100");
    expect(base("http://127.0.0.1:3100/")).toBe("http://127.0.0.1:3100");
  });

  it("ignores anything else", () => {
    for (const v of ["http://evil.example", "http://localhost.evil.example", "ftp://x", "file:///etc/passwd", "not a url", "https://user:pw@gw.example.cn"])
      expect(base(v), v).toBe(OWLPIN_DEFAULT_API);
  });
});

describe("Windows-safe document names", () => {
  it("sanitizes the stem and keeps the extension", () => {
    expect(safeDocName('a<b>c:d"e/f\\g|h?i*j.xlsx')).toBe("a_b_c_d_e_f_g_h_i_j.xlsx");
    expect(safeDocName("报告\u0001\u001f.docx")).toBe("报告__.docx");
    expect(safeDocName("名字. . .xlsx")).toBe("名字.xlsx");
    expect(safeDocName("trailing...")).toBe("trailing");
    expect(safeDocName("CON.xlsx")).toBe("CON_.xlsx");
    expect(safeDocName("nul.docx")).toBe("nul_.docx");
    expect(safeDocName("com1.backup.xlsx")).toBe("com1_.backup.xlsx");
    expect(safeDocName("LPT9")).toBe("LPT9_");
    expect(safeDocName("console.xlsx")).toBe("console.xlsx");
    expect(safeDocName(".xlsx")).toBe("未命名.xlsx");
    const long = safeDocName(`${"长".repeat(300)}.docx`);
    expect(long).toBe(`${"长".repeat(MAX_NAME_STEM)}.docx`);
    expect(derivedName("a.xlsx", "x/y:z")).toBe("a（x_y_z）.xlsx");
  });

  it("applies when the agent creates a document", async () => {
    const meta = await new DocumentStore().create({
      name: "AUX.xlsx",
      ext: "xlsx",
      parentIds: [],
      tool: "test",
      summary: "",
      write: async (f) => {
        const { writeFile } = await import("node:fs/promises");
        await writeFile(f, "x");
      },
    });
    expect(meta.name).toBe("AUX_.xlsx");
    const nasty = await new DocumentStore().create({ name: "..\\..\\evil?.xlsx", ext: "xlsx", parentIds: [], tool: "test", summary: "", write: async (f) => (await import("node:fs/promises")).writeFile(f, "x") });
    expect(nasty.name).toBe(".._.._evil_.xlsx");
  });
});

describe("agent edits apply directly; 放弃 is undoable", () => {
  it("Excel: a large edit to any document applies, and discard → undo → redo round-trips", async () => {
    const docId = (await importSales("direct-a.xlsx")).id;
    const big = { kind: "insertRows" as const, sheet: "销售", at: 2, count: 3 };
    const out = await drafts().addEntry(docId, { author: "agent", label: "插行", ops: [big] });
    const rows = (await drafts().load(docId)).current.sheets[0]!.rows.length;

    await drafts().discard(docId);
    let m = await drafts().load(docId);
    expect(m.draft?.entries ?? []).toHaveLength(0);
    expect(m.current.sheets[0]!.rows.length).toBe(rows - 3);
    expect((await drafts().preview(docId)).draft.canUndo).toBe(true);

    await drafts().undo(docId); // brings the discarded changes back
    m = await drafts().load(docId);
    expect(m.draft?.entries).toHaveLength(1);
    expect(m.current.sheets[0]!.rows.length).toBe(rows);
    expect((await drafts().preview(docId)).draft.canRedo).toBe(true);

    await drafts().redo(docId); // discards again
    expect((await drafts().load(docId)).draft?.entries ?? []).toHaveLength(0);
    await drafts().drop(docId);
    expect(await drafts().drafts.read(docId)).toBeNull();
  });

  it("Word: edits apply directly and discard is undoable", async () => {
    const meta = await importDocx("direct-w.docx");
    const m = await wordDrafts().load(meta.id);
    const id = m.current.find((b) => b.type === "p")!.id;
    const out = await wordDrafts().addEntry(meta.id, { author: "agent", label: "改", ops: [{ kind: "rewrite", id, text: "新标题" }] });
    expect(out.logs.length).toBeGreaterThan(0);
    await wordDrafts().discard(meta.id);
    expect((await wordDrafts().load(meta.id)).draft?.entries ?? []).toHaveLength(0);
    await wordDrafts().undo(meta.id);
    expect((await wordDrafts().load(meta.id)).draft?.entries).toHaveLength(1);
  });

  it("excel_edit applies to a document other than the active one", async () => {
    const active = await importSales("active.xlsx");
    const other = await importSales("other.xlsx");
    const input = (docId: string) => excelEdit.inputSchema.parse({ docId, sheet: "销售", actions: [{ type: "set", range: "B3", values: "西北" }] });
    const elsewhere = await excelEdit.execute(input(other.id), ctxFor({ activeDoc: { docId: active.id }, docs: [] }));
    expect(elsewhere.name).toBe("other.xlsx");
  });
});
