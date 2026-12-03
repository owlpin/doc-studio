import path from "node:path";
import { mkdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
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
    overwriteIfNoDraft: async (id, file, change, ifSig) => {
      if (drafted.has(id)) return null;
      if (ifSig !== undefined && (await fileSignature(store.filePath(await store.get(id)))) !== ifSig) return null;
      return store.overwrite(id, file, change);
    },
    validate: async () => {},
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
  it("a file made in the app is bound to where it is first saved: later saves go there", async () => {
    const parent = await store.importFile(await original());
    const made = await store.create({ name: "汇总.csv", ext: "csv", parentIds: [parent.id], tool: "excel_write", summary: "", write: (out) => writeFile(out, "x\n1\n") });
    const folder = path.join(dir, `saved${++n}`);
    await mkdir(folder, { recursive: true });
    const saved = path.join(folder, "汇总-导出.csv");
    await writeFile(saved, await snapshot(made.id));
    const lf = linkedFiles();
    const bound = await lf.bind(made.id, saved);
    expect(bound.link?.path).toBe(saved);
    expect(bound.name).toBe("汇总-导出.csv");
    // Still under the file it came from.
    expect(bound.rootId).toBe(parent.id);
    const next = path.join(folder, "next.csv");
    await writeFile(next, "x\n2\n");
    await store.overwrite(made.id, next);
    await lf.save(made.id);
    expect(await readFile(saved, "utf8")).toBe("x\n2\n");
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
    await expect(lf.pullOriginal(doc.id)).rejects.toThrow(/待确认/);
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

  it("reads links written by older versions (stale / unpushed)", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const p = path.join(store.docsDir, doc.id, "link.json");
    await writeFile(p, JSON.stringify({ ...JSON.parse(await readFile(p, "utf8")), stale: true, unpushed: true }));
    const link = (await store.get(doc.id)).link!;
    expect(link.outsideChanged).toBe(true);
    expect(link.unsaved).toBe(true);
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
