import path from "node:path";
import { readFile, rename, stat, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { makeSalesXlsx, makeSampleDocx, tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { DraftService } = await import("../agent/lib/drafts/service");
const { WordDraftService } = await import("../agent/lib/drafts/word-service");
const { readWorkbook } = await import("../agent/lib/formats/excel/read");
const { readDocx } = await import("../agent/lib/formats/word/read");
const { writeDocx } = await import("../agent/lib/formats/word/write");
const { paraText } = await import("../agent/lib/formats/word/model");
const { ExternalEditor } = await import("../electron/external-edit");
type ExternalImport = import("../electron/external-edit").ExternalImport;
type Para = import("../agent/lib/formats/word/model").Para;

const store = new DocumentStore();
const excel = new DraftService(store, (p) => readWorkbook(p));
const word = new WordDraftService(store);
const serviceFor = async (id: string) => ((await store.get(id)).format === "word" ? word : excel);

function editor(events: ExternalImport[], opened: string[] = [], errors: string[] = []) {
  return new ExternalEditor({
    store,
    render: async (id, d, stem) => (await (await serviceFor(id)).render(id, (ext) => path.join(d, `${stem}.${ext}`))).path,
    draftVersion: async (id) => {
      const d = await (await serviceFor(id)).drafts.read(id);
      return d?.entries.length ? d.version : null;
    },
    validate: async (file) => {
      if (file.endsWith(".docx")) await readDocx(file);
      else await readWorkbook(file);
    },
    openPath: async (file) => {
      opened.push(file);
      return "";
    },
    onImported: (e) => events.push(e),
    onError: (m) => errors.push(m),
    timing: { debounceMs: 40, settleMs: 20, retries: 2 },
  });
}

async function until(cond: () => boolean, ms = 5000) {
  const t0 = Date.now();
  while (!cond()) {
    if (Date.now() - t0 > ms) throw new Error("timed out");
    await new Promise((r) => setTimeout(r, 20));
  }
}
async function writeAndReturn(file: string, bytes: Buffer) {
  await writeFile(file, bytes);
  return file;
}
const pause = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** What a client does on save: write a temp file next to the document, then rename it over. */
async function clientSave(copy: string, bytes: Buffer) {
  const tmp = path.join(path.dirname(copy), "~WRL0001.tmp");
  await writeFile(tmp, bytes);
  await rename(tmp, copy);
}

/** The docx with its first body paragraph replaced. */
async function edited(file: string, text: string) {
  const doc = await readDocx(file);
  const final = doc.blocks.map((b) => (b.id === "b2" ? { ...(b as Para), runs: [{ t: text, m: {} }] } : b));
  return writeDocx({ base: file, initial: doc, final });
}

describe("open in the desktop client", () => {
  it("opens a named copy; each save there replaces the document and is one history entry", async () => {
    const src = path.join(dir, "报告.docx");
    await makeSampleDocx(src);
    const id = (await store.importFile(src)).id;
    const original = await readFile(store.filePath(await store.get(id)));
    const events: ExternalImport[] = [];
    const opened: string[] = [];
    const errors: string[] = [];
    const ed = editor(events, opened, errors);

    await ed.open(id);
    const copy = opened[0]!;
    expect(path.basename(copy)).toBe("报告.docx");
    expect((await readFile(copy)).equals(original)).toBe(true);

    // Lock files and unchanged saves are ignored.
    await writeFile(path.join(path.dirname(copy), "~$报告.docx"), "lock");
    await clientSave(copy, original);
    await pause(200);
    await ed.idle();
    expect(events).toHaveLength(0);

    await clientSave(copy, await edited(copy, "客户端里改的第一版"));
    await until(() => events.length === 1);
    expect(events[0]).toEqual({ docId: id, name: "报告.docx" });
    expect(paraText((await readDocx(store.filePath(await store.get(id)))).blocks[2] as Para)).toBe("客户端里改的第一版");
    // No new document: the replaced content is a history entry of this one.
    expect((await store.list()).filter((d) => !d.backupOf && d.rootId === id)).toHaveLength(1);
    const [backup] = (await store.list()).filter((d) => d.backupOf === id);
    expect(backup!.change).toMatchObject({ kind: "client", summary: "在客户端中修改" });
    expect((await readFile(store.filePath(backup!))).equals(original)).toBe(true);

    // Saving again is another entry.
    await clientSave(copy, await edited(copy, "第二版"));
    await until(() => events.length === 2);
    expect(paraText((await readDocx(store.filePath(await store.get(id)))).blocks[2] as Para)).toBe("第二版");
    expect((await store.get(id)).size).toBe((await stat(store.filePath(await store.get(id)))).size);
    expect((await store.history(id)).undo).toHaveLength(2);

    // The copy still shows the document: opening again reuses it.
    await ed.open(id);
    expect(opened.at(-1)).toBe(copy);

    // While the document has changes not yet written (a draft), a save there isn't imported.
    await word.addEntry(id, { author: "agent", label: "删", ops: [{ kind: "delete", ids: ["b4"] }] });
    await clientSave(copy, await edited(copy, "第三版"));
    await until(() => errors.length === 1);
    expect(errors[0]).toMatch(/AI 的修改正在写入/);
    expect(events).toHaveLength(2);
    await word.drop(id);
    ed.close();
  });

  it("opening again imports a client save not imported yet before it makes a new copy", async () => {
    const src = path.join(dir, "再开.docx");
    await makeSampleDocx(src);
    const id = (await store.importFile(src)).id;
    const events: ExternalImport[] = [];
    const opened: string[] = [];
    const ed = editor(events, opened);
    await ed.open(id);
    const copy = opened[0]!;
    // Changed in the app meanwhile (an AI edit saved), then saved in the client and opened again at once.
    await store.overwrite(id, await writeAndReturn(path.join(dir, "ai.docx"), await edited(copy, "AI 改的")), { kind: "edit", summary: "AI" });
    await clientSave(copy, await edited(copy, "客户端改的"));
    await ed.open(id);
    expect(events).toEqual([{ docId: id, name: "再开.docx", replacedNewer: true }]);
    const doc = await readDocx(store.filePath(await store.get(id)));
    expect(doc.blocks.map((b) => (b.type === "p" ? paraText(b) : "")).join("|")).toContain("客户端改的");
    // The copy (holding the client's edit) was kept and opened again.
    expect(opened[1]).toBe(copy);
    expect((await stat(copy)).isFile()).toBe(true);
    ed.close();
  });

  it("a half-written file isn't imported; the complete one is", async () => {
    const src = path.join(dir, "半截.docx");
    await makeSampleDocx(src);
    const id = (await store.importFile(src)).id;
    const events: ExternalImport[] = [];
    const opened: string[] = [];
    const errors: string[] = [];
    const ed = editor(events, opened, errors);
    await ed.open(id);
    const copy = opened[0]!;
    const good = await edited(copy, "完整");
    await clientSave(copy, good.subarray(0, 200));
    await until(() => errors.length === 1);
    expect(events).toHaveLength(0);
    await clientSave(copy, good);
    await until(() => events.length === 1);
    ed.close();
  });

  it("opens the draft as previewed (changes not yet written included) without touching it", async () => {
    const src = path.join(dir, "销售.xlsx");
    await makeSalesXlsx(src);
    const id = (await store.importFile(src)).id;
    await excel.addEntry(id, { author: "agent", label: "改", ops: [{ kind: "setCells", sheet: "销售", cells: [{ r: 2, c: 1, v: "西部" }] }] });
    const before = await excel.drafts.read(id);
    const opened: string[] = [];
    const ed = editor([], opened);
    await ed.open(id);
    const copy = opened[0]!;
    expect(path.basename(copy)).toBe("销售.xlsx");
    const wb = await readWorkbook(copy);
    expect(wb.sheets.find((s) => s.name === "销售")!.rows[2]![1]).toBe("西部");
    expect(await excel.drafts.read(id)).toEqual(before);
    const orig = await readWorkbook(store.filePath(await store.get(id)));
    expect(orig.sheets.find((s) => s.name === "销售")!.rows[2]![1]).not.toBe("西部");
    ed.close();
  });

  it("after a restart, saves made while the app was closed are imported", async () => {
    const src = path.join(dir, "重启.docx");
    await makeSampleDocx(src);
    const id = (await store.importFile(src)).id;
    const opened: string[] = [];
    const first = editor([], opened);
    await first.open(id);
    first.close();
    const copy = opened[0]!;
    await clientSave(copy, await edited(copy, "关着的时候改的"));

    const events: ExternalImport[] = [];
    const second = editor(events);
    await second.restore();
    await until(() => events.length === 1);
    expect(events[0]).toMatchObject({ docId: id });
    second.close();
  });
});

describe("session registry", () => {
  it("survives concurrent writes", async () => {
    const ed = editor([]);
    await Promise.all(Array.from({ length: 50 }, () => (ed as any).persist()));
    expect(JSON.parse(await readFile(path.join(ed.dir, "sessions.json"), "utf8"))).toBeInstanceOf(Array);
  });

  it("keeps the copies when the registry can't be read", async () => {
    const ed = editor([]);
    const { mkdir } = await import("node:fs/promises");
    const kept = path.join(ed.dir, "d_keepme01", "表.xlsx");
    await mkdir(path.dirname(kept), { recursive: true });
    await writeFile(kept, "edits");
    await writeFile(path.join(ed.dir, "sessions.json"), "[{\"sourceId\":");
    await ed.restore();
    expect((await stat(kept)).isFile()).toBe(true);
  });
});

describe("open() races", () => {
  it("a double open starts one session and one watcher", async () => {
    const src = path.join(dir, "双击.xlsx");
    await makeSalesXlsx(src);
    const id = (await store.importFile(src)).id;
    const opened: string[] = [];
    const ed = editor([], opened);
    let starts = 0;
    const start = (ed as any).start.bind(ed);
    (ed as any).start = (...args: unknown[]) => (starts++, start(...args));
    await Promise.all([ed.open(id), ed.open(id), ed.restore()]);
    expect(starts).toBe(1);
    expect(opened).toHaveLength(2);
    expect(opened[0]).toBe(opened[1]);
    expect((await stat(opened[0]!)).isFile()).toBe(true);
    expect([...(ed as any).sessions.values()].filter((s: any) => s.sourceId === id)).toHaveLength(1);
    await ed.forget(id);
  });
});
