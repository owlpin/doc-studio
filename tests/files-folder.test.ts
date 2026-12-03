import path from "node:path";
import { mkdir, readFile, writeFile } from "node:fs/promises";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore, isInside } = await import("../agent/lib/document-store");

const folder = path.join(dir, "我的文件");
const store = new DocumentStore();

const make = (name: string, parentIds: string[] = [], content = "a,b\n1,2\n", extra: { dir?: string } = {}) =>
  store.create({ name, ext: path.extname(name).slice(1), parentIds, tool: "t", summary: "s", write: (f) => writeFile(f, content), ...extra });

describe("file folder", () => {
  it("without a folder, documents stay inside the app as before", async () => {
    expect(await store.filesFolder()).toBeNull();
    const meta = await make("旧.csv");
    expect(meta.link).toBeUndefined();
  });

  it("new documents are written to the folder as real files, bound to them", async () => {
    await store.setFilesFolder(folder);
    expect(await store.filesFolder()).toBe(path.resolve(folder));
    const meta = await make("报告.csv", [], "x\n1\n");
    expect(meta.link?.path).toBe(path.join(folder, "报告.csv"));
    expect(meta.name).toBe("报告.csv");
    expect(await readFile(meta.link!.path, "utf8")).toBe("x\n1\n");
    expect(await readFile(store.filePath(meta), "utf8")).toBe("x\n1\n");
  });

  it("never overwrites a file: a taken name gets a number", async () => {
    await writeFile(path.join(folder, "汇总.csv"), "mine\n");
    const a = await make("汇总.csv");
    const b = await make("汇总.csv");
    expect(path.basename(a.link!.path)).toBe("汇总（2）.csv");
    expect(path.basename(b.link!.path)).toBe("汇总（3）.csv");
    expect(await readFile(path.join(folder, "汇总.csv"), "utf8")).toBe("mine\n");
  });

  it("derived files go next to a parent inside the folder, else to the folder's top", async () => {
    const sub = path.join(folder, "十月");
    await mkdir(sub, { recursive: true });
    await writeFile(path.join(sub, "考勤.csv"), "a\n1\n");
    const inside = await store.openFile(path.join(sub, "考勤.csv"));
    expect((await make("考勤报告.csv", [inside.id])).link!.path).toBe(path.join(sub, "考勤报告.csv"));

    const elsewhere = path.join(dir, "下载");
    await mkdir(elsewhere, { recursive: true });
    await writeFile(path.join(elsewhere, "外部.csv"), "a\n1\n");
    const outside = await store.openFile(path.join(elsewhere, "外部.csv"));
    expect((await make("外部报告.csv", [outside.id])).link!.path).toBe(path.join(folder, "外部报告.csv"));

    // An explicit folder wins.
    expect((await make("指定.csv", [outside.id], "a\n", { dir: sub })).link!.path).toBe(path.join(sub, "指定.csv"));
  });

  it("openFile returns the same document for the same file", async () => {
    const file = path.join(folder, "同一个.csv");
    await writeFile(file, "a\n");
    expect((await store.openFile(file)).id).toBe((await store.openFile(file)).id);
  });

  it("a failed write leaves no file behind", async () => {
    await expect(
      store.create({ name: "坏.csv", ext: "csv", parentIds: [], tool: "t", summary: "s", write: async () => { throw new Error("boom"); } }),
    ).rejects.toThrow("boom");
    await expect(readFile(path.join(folder, "坏.csv"))).rejects.toThrow();
  });

  it("a bound document that changes type gets a file of the new type next to the old one", async () => {
    const csv = path.join(folder, "转换.csv");
    await writeFile(csv, "a\n1\n");
    const doc = await store.openFile(csv);
    const src = path.join(dir, "new.xlsx");
    await writeFile(src, "PK-not-really");
    const next = await store.overwrite(doc.id, src, { kind: "edit", summary: "加工作表" }, { ext: "xlsx" });
    expect(next.link?.path).toBe(path.join(folder, "转换.xlsx"));
    expect(next.name).toBe("转换.xlsx");
    expect(await readFile(next.link!.path, "utf8")).toBe("PK-not-really");
    expect(await readFile(csv, "utf8")).toBe("a\n1\n");
  });

  it("remembers every folder opened, and the windows open; new files go near a source in any of them", async () => {
    const second = path.join(dir, "第二个");
    await store.setFilesFolder(second);
    expect(await store.filesFolder()).toBe(second);
    expect(await store.knownFolders()).toEqual([second, path.resolve(folder)]);

    // A source in the first folder: its report goes next to it, though the second is the current one.
    const sub = path.join(folder, "子");
    await mkdir(sub, { recursive: true });
    await writeFile(path.join(sub, "源.csv"), "a\n");
    const src = await store.openFile(path.join(sub, "源.csv"));
    expect((await make("源报告.csv", [src.id])).link!.path).toBe(path.join(sub, "源报告.csv"));
    // No source: the current folder.
    expect((await make("无源.csv")).link!.path).toBe(path.join(second, "无源.csv"));

    await store.setOpenFolders([folder, second, folder]);
    expect(await store.openFolders()).toEqual([path.resolve(folder), second]);
    await store.setFilesFolder(folder);
    expect(await store.knownFolders()).toEqual([path.resolve(folder), second]);
    expect(await store.openFolders()).toEqual([path.resolve(folder), second]);
  });

  it("forgetting a folder takes it off the list; the current one gives way", async () => {
    const extra = path.join(dir, "临时");
    await store.setFilesFolder(extra);
    await store.setOpenFolders([extra, folder]);
    await store.forgetFolder(extra, folder);
    expect(await store.filesFolder()).toBe(path.resolve(folder));
    expect(await store.knownFolders()).not.toContain(extra);
    expect(await store.openFolders()).toEqual([path.resolve(folder)]);
    // Its files stay.
    expect((await import("node:fs")).existsSync(extra)).toBe(true);
  });

  it("window folders", async () => {
    const { windowFolders } = await import("../electron/window-folders");
    windowFolders.set(1, "/a/b/");
    windowFolders.set(2, "/c");
    windowFolders.set(3, "/a/b");
    expect(windowFolders.all()).toEqual(["/a/b", "/c"]);
    expect(windowFolders.find("/c/")).toBe(2);
    windowFolders.delete(2);
    expect(windowFolders.find("/c")).toBeUndefined();
  });

  it("a file opened from a window stays there, unless another open window's folder holds it", async () => {
    const { folderForFile } = await import("../electron/window-folders");
    const open = ["/home/a", "/home/b"];
    expect(folderForFile("/home/a", "/home/a/x/1.csv", open)).toBeNull();
    expect(folderForFile("/home/a", "/home/b/sub/2.csv", open)).toBe("/home/b");
    // Never its own folder: a file doesn't bring its folder along.
    expect(folderForFile("/home/a", "/Users/me/Downloads/3.csv", open)).toBeNull();
  });

  it("isInside", () => {
    expect(isInside("/a/b", "/a/b")).toBe(true);
    expect(isInside("/a/b", "/a/b/c")).toBe(true);
    expect(isInside("/a/b", "/a/bc")).toBe(false);
    expect(isInside("/a/b", "/a")).toBe(false);
  });
});
