import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";
import { mkdir, readFile, rm, writeFile } from "node:fs/promises";
import path from "node:path";
import { describe, expect, it } from "vitest";
import { tmpDir } from "./helpers";

const dir = await tmpDir();
process.env.DOC_STUDIO_WORKSPACE = path.join(dir, "ws");

const { DocumentStore } = await import("../agent/lib/document-store");
const { FilesFolder, cleanName } = await import("../electron/files-folder");

const root = path.join(dir, "文件");
const store = new DocumentStore();
await store.setFilesFolder(root);

const forgotten: string[] = [];
let changes = 0;
const files = new FilesFolder({
  root,
  store,
  trash: (p) => rm(p, { recursive: true }),
  forget: async (id) => {
    forgotten.push(id);
    await store.remove(id);
  },
  onChanged: () => changes++,
  debounceMs: 20,
});

const put = async (rel: string, content = "a\n1\n") => {
  const p = path.join(root, rel);
  await mkdir(path.dirname(p), { recursive: true });
  await writeFile(p, content);
  return p;
};

describe("file folder tree", () => {
  it("lists folders first, only document types, no hidden or lock files", async () => {
    await put("b.xlsx");
    await put("a.docx");
    await put("说明.txt");
    await put(".hidden.csv");
    await put("~$a.docx");
    await put("node_modules/x.csv");
    await put("十月/考勤.csv");
    const { nodes, truncated } = await files.tree();
    expect(truncated).toBe(false);
    expect(nodes.map((n) => n.name)).toEqual(["十月", "a.docx", "b.xlsx"]);
    expect(nodes[0]!.children!.map((n) => n.name)).toEqual(["考勤.csv"]);
  });

  it("refuses paths outside the folder", async () => {
    await expect(files.open(path.join(dir, "ws", "x.csv"))).rejects.toThrow(/只能操作文件夹里的文件/);
    await expect(files.rename(root, "x")).rejects.toThrow(/只能操作/);
    await expect(files.trash(path.join(root, ".."))).rejects.toThrow(/只能操作/);
    await expect(files.open("relative.csv")).rejects.toThrow(/无效的路径/);
  });

  it("opening a file binds it once", async () => {
    const p = await put("打开.csv");
    const a = await files.open(p);
    expect(a.link?.path).toBe(p);
    expect((await files.open(p)).id).toBe(a.id);
  });

  it("rename keeps the extension and the bound document follows", async () => {
    const p = await put("旧名.csv");
    const doc = await files.open(p);
    const next = await files.rename(p, "新名");
    expect(next).toBe(path.join(root, "新名.csv"));
    expect((await store.get(doc.id)).link?.path).toBe(next);
    expect((await store.get(doc.id)).name).toBe("新名.csv");
    await put("占用.csv");
    await expect(files.rename(next, "占用.csv")).rejects.toThrow(/已经有/);
    expect(() => cleanName("a/b")).not.toThrow();
    expect(() => cleanName("  ")).toThrow(/不能为空/);
  });

  it("moving a folder carries the documents bound to files in it", async () => {
    const p = await put("项目/数据/表.csv");
    const doc = await files.open(p);
    const dest = await files.mkdir(root, "归档");
    const moved = await files.move(path.join(root, "项目"), dest);
    expect(moved).toBe(path.join(root, "归档", "项目"));
    expect((await store.get(doc.id)).link?.path).toBe(path.join(moved, "数据", "表.csv"));
    await expect(files.move(dest, path.join(dest, "项目"))).rejects.toThrow(/自己里面/);
  });

  it("duplicate copies a file next to it, numbering taken names", async () => {
    const p = await put("预算.xlsx", "v1");
    expect(await files.duplicate(p)).toBe(path.join(root, "预算 副本.xlsx"));
    expect(await files.duplicate(p)).toBe(path.join(root, "预算 副本 2.xlsx"));
    expect(await readFile(path.join(root, "预算 副本 2.xlsx"), "utf8")).toBe("v1");
    await expect(files.duplicate(root)).rejects.toThrow(/只能操作/);
  });

  it("mkdir numbers a taken default name", async () => {
    const a = await files.mkdir(root);
    const b = await files.mkdir(root);
    expect(path.basename(a)).toBe("新建文件夹");
    expect(path.basename(b)).toBe("新建文件夹 2");
  });

  it("trash removes the files and the documents bound to them", async () => {
    const p = await put("回收/x.csv");
    const doc = await files.open(p);
    await files.trash(path.join(root, "回收"));
    expect(existsSync(p)).toBe(false);
    expect(forgotten).toContain(doc.id);
  });

  it("says when the folder changed", async () => {
    await files.start();
    await new Promise((r) => setTimeout(r, 150));
    const before = changes;
    await put("新文件.csv");
    const t0 = Date.now();
    while (changes === before && Date.now() - t0 < 3000) await new Promise((r) => setTimeout(r, 20));
    files.close();
    expect(changes).toBeGreaterThan(before);
  });

  const canMakeDoc = process.platform === "darwin" && existsSync("/usr/bin/textutil");
  it.runIf(canMakeDoc)("a .doc opens as a .docx converted next to it, once", async () => {
    const html = path.join(dir, "n.html");
    await writeFile(html, "<html><body><p>通知</p></body></html>");
    const doc = path.join(root, "通知.doc");
    execFileSync("/usr/bin/textutil", ["-convert", "doc", html, "-output", doc]);
    const a = await files.open(doc);
    expect(a.link?.path).toBe(path.join(root, "通知.docx"));
    expect((await readFile(a.link!.path)).subarray(0, 2).toString()).toBe("PK");
    expect((await files.open(doc)).id).toBe(a.id);
  });
});
