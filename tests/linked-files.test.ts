import path from "node:path";
import { mkdir, readFile, rename, rm, stat, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { LinkedFiles, LinkConflictError } = await import("../electron/linked-files");

const store = new DocumentStore();

/** Documents with unsaved changes (stands in for the draft store). */
const drafted = new Set<string>();

function linkedFiles(synced: string[] = []) {
  return new LinkedFiles({
    store,
    draftVersion: async (id) => (drafted.has(id) ? 1 : null),
    overwriteIfNoDraft: async (id, file) => (drafted.has(id) ? null : store.overwrite(id, file)),
    validate: async () => {},
    onSynced: (id) => synced.push(id),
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
    await lf.pushOut(made.id);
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

  it("a change saved in the app (autosave, undo…) goes out to the original at the next check", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    const ino = (await stat(file)).ino;
    // As the agent's autosave does: the snapshot is replaced, nothing pushes it.
    await store.overwrite(doc.id, await original("a,b\n5,5\n"), { kind: "edit", summary: "改" });
    await lf.check(doc.id);
    expect(await readFile(file, "utf8")).toBe("a,b\n5,5\n");
    expect((await stat(file)).ino).toBe(ino);
    // In sync again: another check changes nothing.
    await lf.check(doc.id);
    expect((await store.list()).filter((d) => d.backupOf === doc.id)).toHaveLength(1);
    expect((await store.get(doc.id)).link?.unpushed).toBeUndefined();
  });

  it("when the original changed too, it wins; the app's change stays in the history", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const synced: string[] = [];
    const lf = linkedFiles(synced);
    await store.overwrite(doc.id, await original("a,b\n6,6\n"), { kind: "edit", summary: "应用内" });
    await writeFile(file, "a,b\n7,7\n");
    await lf.check(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n7,7\n");
    expect(await readFile(file, "utf8")).toBe("a,b\n7,7\n");
    const kept = (await store.list()).filter((d) => d.backupOf === doc.id).map((d) => d.change?.summary);
    expect(kept).toContain("应用内");
    expect(synced).toEqual([doc.id]);
  });

  it("writes a save back in place (same file id); an outside edit under unsaved changes is a conflict", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    const ino = (await stat(file)).ino;

    // Saved in the app: the snapshot changes, then goes out to the original.
    await lf.assertInSync(doc.id);
    await store.overwrite(doc.id, await original("a,b\n2,2\n"));
    await lf.pushOut(doc.id);
    expect(await readFile(file, "utf8")).toBe("a,b\n2,2\n");
    expect((await stat(file)).ino).toBe(ino);
    await lf.check(doc.id);
    expect((await store.list()).filter((d) => d.backupOf === doc.id)).toHaveLength(1);

    // Edited outside while the app has unsaved changes: not pulled in, and saving asks first.
    drafted.add(doc.id);
    await writeFile(file, "a,b\n3,3\n");
    await lf.check(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n2,2\n");
    expect((await store.get(doc.id)).link?.stale).toBe(true);
    await expect(lf.assertInSync(doc.id)).rejects.toBeInstanceOf(LinkConflictError);

    // Changes discarded: the outside edit comes in.
    drafted.delete(doc.id);
    await lf.check(doc.id);
    expect(await snapshot(doc.id)).toBe("a,b\n3,3\n");
    await lf.assertInSync(doc.id);
    lf.close();
  });

  it("marks a deleted original missing; relocating binds the new file and pulls it in", async () => {
    const file = await original();
    const doc = await store.importFile(file, { link: true });
    const lf = linkedFiles();
    await rm(file);
    await lf.check(doc.id);
    expect((await store.get(doc.id)).link?.missing).toBe(true);
    await expect(lf.pushOut(doc.id)).rejects.toThrow(/找不到/);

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
