import path from "node:path";
import { mkdir, readdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore, fileSignature } = await import("../agent/lib/document-store");
const { LinkedFiles, LinkConflictError } = await import("../electron/linked-files");

const store = new DocumentStore();

/** Documents with unsaved changes (stands in for the draft store). */
const drafted = new Set<string>();

function linkedFiles(synced: string[] = [], autoUpdated: string[] = []) {
  return new LinkedFiles({
    store,
    draftVersion: async (id) => (drafted.has(id) ? 1 : null),
    overwriteIfNoDraft: async (id, file, change, ifSig, ext) => {
      if (drafted.has(id)) return null;
      if (ifSig !== undefined && (await fileSignature(store.filePath(await store.get(id)))) !== ifSig) return null;
      return store.overwrite(id, file, change, { ext });
    },
    // A file starting with "BROKEN" can't be read (a write cut short).
    validate: async (file) => {
      if ((await readFile(file, "utf8")).startsWith("BROKEN")) throw new Error("bad file");
    },
    onSynced: (id) => synced.push(id),
    onAutoUpdated: (id) => autoUpdated.push(id),
    timing: { debounceMs: 30, settleMs: 15, retries: 1 },
  });
}

async function until(cond: () => boolean | Promise<boolean>, ms = 5000) {
  const t0 = Date.now();
  while (!(await cond())) {
    if (Date.now() - t0 > ms) throw new Error("timed out");
    await new Promise((r) => setTimeout(r, 20));
  }
}

/** Track a document and give the folder watch a moment to start (macOS drops events made right after). */
async function watching(lf: InstanceType<typeof LinkedFiles>, id: string) {
  await lf.track(id);
  await new Promise((r) => setTimeout(r, 150));
}

let n = 0;
/** A fresh original in its own folder. */
async function original(content = "a,b\n1,2\n") {
  const folder = path.join(dir, `src${++n}`);
  await mkdir(folder, { recursive: true });
  const file = path.join(folder, "销售.csv");
  await writeFile(file, content);
  return file;
}

const snapshot = async (id: string) => readFile(store.filePath(await store.get(id)), "utf8");

describe("documents bound to their original file", () => {
  it("a copy kept in another type is saved next to the original, which stays as it is", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    // An edit that could only be kept as .xlsx (stands in for a .xls or a CSV with several sheets).
    const next = path.join(path.dirname(file), "..", `next${n}.xlsx`);
    await writeFile(next, "workbook");
    // Taken already: the new file gets another name.
    await writeFile(path.join(path.dirname(file), "销售.xlsx"), "someone else's");
    const converted = await store.overwrite(doc.id, next, { kind: "edit", summary: "" }, { ext: "xlsx" });
    expect(converted.link?.path).toBe(path.resolve(file));
    expect(converted.name).toBe("销售.xlsx");
    await lf.check(doc.id);
    expect((await store.get(doc.id)).link?.unsaved).toBe(true);
    const saved = await lf.save(doc.id);
    const target = path.join(path.dirname(file), "销售 (2).xlsx");
    expect(saved.link?.path).toBe(target);
    expect(saved.link?.unsaved).toBeFalsy();
    expect(saved.name).toBe("销售 (2).xlsx");
    expect(await readFile(target, "utf8")).toBe("workbook");
    expect(await readFile(file, "utf8")).toBe("a,b\n1,2\n");
    expect(await readFile(path.join(path.dirname(file), "销售.xlsx"), "utf8")).toBe("someone else's");
    lf.close();
  });

  it("a copy kept in another type asks first when the original changed elsewhere", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    const next = path.join(path.dirname(file), "..", `conv${n}.xlsx`);
    await writeFile(next, "workbook");
    await store.overwrite(doc.id, next, { kind: "edit", summary: "x" }, { ext: "xlsx" });
    await writeFile(file, "a,b\n9,9\n"); // edited elsewhere
    await expect(lf.save(doc.id)).rejects.toBeInstanceOf(LinkConflictError);
    expect(await readFile(file, "utf8")).toBe("a,b\n9,9\n");
    // 仍然保存: next to it, the original untouched.
    const saved = await lf.save(doc.id, { force: true });
    expect(saved.link!.path.endsWith(".xlsx")).toBe(true);
    expect(await readFile(file, "utf8")).toBe("a,b\n9,9\n");
  });

  it("a CSV save cut short (still readable) is recovered at start", async () => {
    const before = "a,b\n" + "1,2\n".repeat(50);
    const file = await original(before);
    const doc = await store.importFile(file, { link: true });
    const after = "a,b\n" + "3,4\n".repeat(50);
    await writeFile(store.filePath(await store.get(doc.id)), after);
    // What save() leaves while writing: the original kept aside, half of the new content written.
    await mkdir(path.join(store.root, "saving"), { recursive: true });
    await writeFile(path.join(store.root, "saving", `${doc.id}.csv`), before);
    await writeFile(file, after.slice(0, 60));
    const errors: string[] = [];
    const lf = new LinkedFiles({ ...(linkedFiles() as any).deps, onError: (m: string) => errors.push(m) });
    await lf.start();
    expect(await readFile(file, "utf8")).toBe(before);
    expect(errors[0]).toContain("原文件已恢复");
    lf.close();
  });

  it("更新副本 on a copy kept in another type takes the original's type back", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const next = path.join(path.dirname(file), "..", `next${n}.xlsx`);
    await writeFile(next, "workbook");
    await store.overwrite(doc.id, next, { kind: "edit", summary: "" }, { ext: "xlsx" });
    const lf = linkedFiles();
    const pulled = await lf.pullOriginal(doc.id);
    expect(pulled.ext).toBe("csv");
    expect(pulled.name).toBe("销售.csv");
    expect(await snapshot(doc.id)).toBe("a,b\n1,2\n");
    lf.close();
  });

  it("a save cut short is recovered at start: a broken original gets its content back", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const next = path.join(path.dirname(file), "..", `next${n}.csv`);
    await writeFile(next, "a,b\n9,9\n");
    await store.overwrite(doc.id, next);
    // The app stopped mid-write: the original's content was kept, the original is half written.
    await mkdir(path.join(store.root, "saving"), { recursive: true });
    await writeFile(path.join(store.root, "saving", `${doc.id}.csv`), await readFile(file));
    await writeFile(file, "BROKEN a,b\n9");
    const errors: string[] = [];
    const lf = new LinkedFiles({ ...(linkedFiles() as any).deps, onError: (m: string) => errors.push(m) });
    await lf.start();
    await lf.idle();
    expect(await readFile(file, "utf8")).toBe("a,b\n1,2\n");
    expect(errors[0]).toContain("被中断");
    const meta = await store.get(doc.id);
    expect(meta.link?.unsaved).toBe(true);
    expect(meta.link?.outsideChanged).toBeFalsy();
    expect(await snapshot(doc.id)).toBe("a,b\n9,9\n");
    lf.close();
  });

  it("a save cut short after the write finished is just marked saved", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const next = path.join(path.dirname(file), "..", `next${n}.csv`);
    await writeFile(next, "a,b\n7,7\n");
    await store.overwrite(doc.id, next);
    await mkdir(path.join(store.root, "saving"), { recursive: true });
    await writeFile(path.join(store.root, "saving", `${doc.id}.csv`), await readFile(file));
    await writeFile(file, "a,b\n7,7\n");
    const lf = linkedFiles();
    await lf.start();
    await lf.idle();
    const meta = await store.get(doc.id);
    expect(meta.link?.unsaved).toBeFalsy();
    expect(meta.link?.outsideChanged).toBeFalsy();
    expect(await readdir(path.join(store.root, "saving"))).toEqual([]);
    lf.close();
  });

  it("binds on import; importing the same file again returns the same document", async () => {
    const file = await original();
    const a = await store.importFile(file, { link: true });
    expect(a.link?.path).toBe(path.resolve(file));
    expect(a.name).toBe("销售.csv");
    expect((await store.importFile(file, { link: true })).id).toBe(a.id);
    // Not bound: a plain copy, as before.
    expect((await store.importFile(file)).link).toBeUndefined();
  });

  it("follows a rename in the same folder", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    await watching(lf, doc.id);
    const renamed = path.join(path.dirname(file), "销售-最终.csv");
    await rename(file, renamed);
    await until(async () => (await store.get(doc.id)).name === "销售-最终.csv");
    const meta = await store.get(doc.id);
    expect(meta.link?.path).toBe(renamed);
    expect(meta.link?.missing).toBeUndefined();
    expect(await snapshot(doc.id)).toBe("a,b\n1,2\n");
    lf.close();
  });

  it("pulls in an edit saved by renaming a temp file over the original, keeping a backup", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const synced: string[] = [];
    const lf = linkedFiles(synced);
    await watching(lf, doc.id);
    const tmp = path.join(path.dirname(file), "~WRL0001.tmp");
    await writeFile(tmp, "a,b\n9,9\n");
    await rename(tmp, file);
    await until(() => synced.includes(doc.id));
    expect(await snapshot(doc.id)).toBe("a,b\n9,9\n");
    expect((await store.get(doc.id)).name).toBe("销售.csv");
    const backups = (await store.list()).filter((d) => d.backupOf === doc.id);
    expect(backups).toHaveLength(1);
    expect(await readFile(store.filePath(backups[0]!), "utf8")).toBe("a,b\n1,2\n");
    lf.close();
  });

  it("a change made in the app (AI edit, undo…) stays in the copy until saved", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    // As the agent's autosave does: the copy is replaced.
    await store.overwrite(doc.id, await original("a,b\n5,5\n"), { kind: "edit", summary: "改" });
    await lf.check(doc.id);
    expect(await readFile(file, "utf8")).toBe("a,b\n1,2\n");
    expect((await store.get(doc.id)).link?.unsaved).toBe(true);
    // Undone back to what the original holds: nothing to save any more.
    await store.overwrite(doc.id, await original("a,b\n1,2\n"), { kind: "undo", summary: "撤销" });
    await lf.check(doc.id);
    expect((await store.get(doc.id)).link?.unsaved).toBeUndefined();
    lf.close();
  });

  it("saves in place (same file id) while the original is as last synced", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    const ino = (await stat(file)).ino;
    await store.overwrite(doc.id, await original("a,b\n2,2\n"));
    await lf.check(doc.id);
    const saved = await lf.save(doc.id);
    expect(await readFile(file, "utf8")).toBe("a,b\n2,2\n");
    expect((await stat(file)).ino).toBe(ino);
    expect(saved.link?.unsaved).toBeUndefined();
    // In sync: a check pulls nothing in.
    await lf.check(doc.id);
    expect((await store.list()).filter((d) => d.backupOf === doc.id)).toHaveLength(1);
    lf.close();
  });

  it("an outside edit is pulled in on its own while the copy has nothing unsaved", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const synced: string[] = [];
    const auto: string[] = [];
    const lf = linkedFiles(synced, auto);
    await writeFile(file, "a,b\n8,8\n");
    await lf.check(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n8,8\n");
    expect(auto).toEqual([doc.id]);
    expect((await store.get(doc.id)).link?.outsideChanged).toBeUndefined();
    lf.close();
  });

  it("when both changed, both are kept: saving is refused until the user picks", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const auto: string[] = [];
    const lf = linkedFiles([], auto);
    await store.overwrite(doc.id, await original("a,b\n6,6\n"), { kind: "edit", summary: "应用内" });
    await writeFile(file, "a,b\n7,7\n");
    await lf.check(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n6,6\n");
    expect(await readFile(file, "utf8")).toBe("a,b\n7,7\n");
    const link = (await store.get(doc.id)).link!;
    expect(link.outsideChanged).toBe(true);
    expect(link.unsaved).toBe(true);
    expect(auto).toEqual([]);
    await expect(lf.save(doc.id)).rejects.toBeInstanceOf(LinkConflictError);
    expect(await readFile(file, "utf8")).toBe("a,b\n7,7\n");

    // 仍然覆盖: the original's content is kept in the history first.
    const saved = await lf.save(doc.id, { force: true });
    expect(await readFile(file, "utf8")).toBe("a,b\n6,6\n");
    expect(saved.link?.outsideChanged).toBeUndefined();
    expect(saved.link?.unsaved).toBeUndefined();
    const mark = (await store.list()).find((d) => d.backupOf === doc.id && d.change?.kind === "mark")!;
    expect(await readFile(store.filePath(mark), "utf8")).toBe("a,b\n7,7\n");
    expect((await store.history(doc.id)).undo).not.toContain(mark.id);
    lf.close();
  });

  it("更新副本 takes the original's content; the copy's unsaved change stays in the history", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    await store.overwrite(doc.id, await original("a,b\n4,4\n"), { kind: "edit", summary: "未保存" });
    await writeFile(file, "a,b\n3,3\n");
    await lf.check(doc.id);
    expect((await store.get(doc.id)).link?.outsideChanged).toBe(true);

    drafted.add(doc.id);
    await expect(lf.pullOriginal(doc.id)).rejects.toThrow(/正在写入/);
    drafted.delete(doc.id);

    const meta = await lf.pullOriginal(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n3,3\n");
    expect(meta.link?.outsideChanged).toBeUndefined();
    expect(meta.link?.unsaved).toBeUndefined();
    const before = (await store.list()).filter((d) => d.backupOf === doc.id);
    expect(await Promise.all(before.map((b) => readFile(store.filePath(b), "utf8")))).toContain("a,b\n4,4\n");
    // Now in sync: saving goes through.
    await lf.save(doc.id);
    lf.close();
  });

  it("an AI edit saved right before an outside edit is pulled in is not replaced", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    await writeFile(file, "a,b\n5,5\n");
    // The AI's save lands after the check saw a clean copy, before the overwrite (under the draft lock).
    const lf = new LinkedFiles({
      store,
      draftVersion: async () => null,
      overwriteIfNoDraft: async (id, src, change, ifSig) => {
        await store.overwrite(id, await original("a,b\n9,9\n"), { kind: "edit", summary: "AI" });
        if (ifSig !== undefined && (await fileSignature(store.filePath(await store.get(id)))) !== ifSig) return null;
        return store.overwrite(id, src, change);
      },
      validate: async () => {},
      onSynced: () => {},
      timing: { debounceMs: 30, settleMs: 15, retries: 1 },
    });
    await lf.check(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n9,9\n");
    expect((await store.get(doc.id)).link?.outsideChanged).toBe(true);
    // The next check (the AI's save triggers one) sees the copy ahead.
    await linkedFiles().check(doc.id);
    expect((await store.get(doc.id)).link?.unsaved).toBe(true);
    lf.close();
  });

  it("marks a deleted original missing; relocating binds the new file and pulls it in", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    await rm(file);
    await lf.check(doc.id);
    expect((await store.get(doc.id)).link?.missing).toBe(true);
    await expect(lf.save(doc.id)).rejects.toThrow(/找不到/);

    const moved = await original("a,b\n7,7\n");
    await expect(lf.relocate(doc.id, moved.replace(/\.csv$/, ".txt"))).rejects.toThrow(/\.csv/);
    const meta = await lf.relocate(doc.id, moved);
    expect(meta.link?.missing).toBeUndefined();
    expect(meta.link?.path).toBe(moved);
    expect(await snapshot(doc.id)).toBe("a,b\n7,7\n");
    lf.close();
  });

  it("backups and versions made from a bound document are plain workspace documents", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    await store.overwrite(doc.id, await original("x\n"));
    const backup = (await store.list()).find((d) => d.backupOf === doc.id)!;
    expect(backup.link).toBeUndefined();
    expect(JSON.parse(await readFile(path.join(store.docsDir, doc.id, "meta.json"), "utf8")).link).toBeUndefined();
  });
});

describe("checking every bound document", () => {
  // On macOS each first look into Downloads / Desktop / Documents can wait on a permission prompt, holding one
  // of libuv's 4 threads: checked all at once, a few originals there hung the app's main process.
  it("checks one document at a time, and a second call joins the running one", async () => {
    const ids: string[] = [];
    for (let i = 0; i < 6; i++) ids.push((await store.importFile(await original(), { link: true })).id);
    let inFlight = 0;
    let most = 0;
    const seen: string[] = [];
    const slowStore = Object.create(store) as typeof store;
    // Listing reads every document's meta at once: only the checks themselves are counted.
    slowStore.list = () => store.list();
    slowStore.get = async (id: string) => {
      inFlight++;
      most = Math.max(most, inFlight);
      if (ids.includes(id)) seen.push(id);
      await new Promise((r) => setTimeout(r, 10));
      inFlight--;
      return store.get(id);
    };
    const lf = new LinkedFiles({
      store: slowStore,
      draftVersion: async () => null,
      overwriteIfNoDraft: async () => null,
      validate: async () => {},
      onSynced: () => {},
      timing: { debounceMs: 30, settleMs: 15, retries: 1 },
    });
    const first = lf.checkAll();
    expect(lf.checkAll()).toBe(first);
    await first;
    lf.close();
    expect(most).toBe(1);
    expect(new Set(seen)).toEqual(new Set(ids));
  });
});
