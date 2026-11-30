import { execFile } from "node:child_process";
import { existsSync } from "node:fs";
import { copyFile, mkdtemp, open, readdir, readFile, rm, writeFile } from "node:fs/promises";
import os from "node:os";
import path from "node:path";
import { pathToFileURL } from "node:url";

/**
 * Legacy Word (.doc, binary) to .docx, using whatever this computer has, best first:
 * LibreOffice (any OS), Word or WPS through COM (Windows), then macOS's built-in textutil, which
 * keeps text, bold/italic and alignment but drops heading styles, images and list numbering.
 */

export type DocConversion = {
  method: "libreoffice" | "word" | "wps" | "textutil" | "copy";
  /** Shown to the user after the import. */
  note: string;
};

const TIMEOUT_MS = 90_000;

function run(file: string, args: string[], timeout = TIMEOUT_MS): Promise<string> {
  return new Promise((resolve, reject) => {
    execFile(file, args, { timeout, windowsHide: true, maxBuffer: 4 * 1024 * 1024 }, (error, stdout, stderr) => {
      if (error) reject(new Error((stderr || error.message).toString().trim().slice(0, 300)));
      else resolve(stdout.toString());
    });
  });
}

function libreOffice(): string | undefined {
  const candidates =
    process.platform === "darwin"
      ? ["/Applications/LibreOffice.app/Contents/MacOS/soffice"]
      : process.platform === "win32"
        ? [
            path.join(process.env.ProgramFiles ?? "C:\\Program Files", "LibreOffice", "program", "soffice.exe"),
            path.join(process.env["ProgramFiles(x86)"] ?? "C:\\Program Files (x86)", "LibreOffice", "program", "soffice.exe"),
          ]
        : ["/usr/bin/soffice", "/usr/bin/libreoffice", "/usr/local/bin/soffice", "/snap/bin/libreoffice"];
  return candidates.find((p) => existsSync(p));
}

async function viaLibreOffice(soffice: string, src: string, outPath: string, tmp: string) {
  // A private profile, so a LibreOffice window the user has open doesn't swallow the request.
  // Percent-encoded, so a temp path with spaces or Chinese (a Windows user name) still works.
  const profile = pathToFileURL(path.join(tmp, "profile")).href;
  const outDir = path.join(tmp, "out");
  await run(soffice, [`-env:UserInstallation=${profile}`, "--headless", "--convert-to", "docx", "--outdir", outDir, src]);
  const produced = (await readdir(outDir)).find((f) => f.toLowerCase().endsWith(".docx"));
  if (!produced) throw new Error("LibreOffice 没有生成 .docx");
  await copyFile(path.join(outDir, produced), outPath);
}

/**
 * Word, then WPS, through COM; prints which one did it. Office started through COM defaults to
 * AutomationSecurity = Low (macros run without asking) and DisplayAlerts = 0 hides every prompt, so macros
 * are force-disabled first (msoAutomationSecurityForceDisable = 3); an app that refuses that setting is
 * skipped rather than opening an untrusted file with macros possibly enabled. The file opens read-only,
 * without conversion prompts, without joining the recent-files list and without updating links.
 */
export const COM_SCRIPT = `
$ErrorActionPreference = 'Stop'
$src = $args[0]; $dst = $args[1]
foreach ($id in @('Word.Application', 'KWPS.Application', 'WPS.Application')) {
  try { $app = New-Object -ComObject $id } catch { continue }
  try { $app.AutomationSecurity = 3 } catch {
    try { $app.Quit() } catch {}
    continue
  }
  try {
    try { $app.Visible = $false } catch {}
    try { $app.DisplayAlerts = 0 } catch {}
    try { $app.Options.UpdateLinksAtOpen = $false } catch {}
    try { $app.Options.ConfirmConversions = $false } catch {}
    # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles
    $doc = $app.Documents.Open($src, $false, $true, $false)
    try { $doc.SaveAs2($dst, 16) } catch { $doc.SaveAs($dst, 12) }
    $doc.Close($false)
    $app.Quit()
    Write-Output $id
    exit 0
  } catch {
    try { $app.Quit() } catch {}
  }
}
exit 2
`;

async function viaCom(src: string, outPath: string, tmp: string): Promise<"word" | "wps"> {
  const script = path.join(tmp, "convert.ps1");
  // UTF-8 with BOM so Windows PowerShell 5 reads the script (and paths in it) correctly.
  await writeFile(script, `\uFEFF${COM_SCRIPT}`, "utf8");
  const out = await run("powershell.exe", ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", script, src, outPath]);
  if (!existsSync(outPath)) throw new Error("Word / WPS 没有生成 .docx");
  return /word/i.test(out) ? "word" : "wps";
}

/** What a ".doc" file really holds, from its first bytes: Word 97–2003 (OLE), RTF, or a renamed .docx (zip). */
async function sniff(src: string): Promise<"ole" | "rtf" | "zip" | "unknown"> {
  const f = await open(src, "r");
  try {
    const { buffer, bytesRead } = await f.read(Buffer.alloc(8), 0, 8, 0);
    const head = buffer.subarray(0, bytesRead);
    if (head.toString("hex") === "d0cf11e0a1b11ae1") return "ole";
    if (head.subarray(0, 5).toString("latin1") === "{\\rtf") return "rtf";
    if (head.subarray(0, 4).toString("hex") === "504b0304") return "zip";
    return "unknown";
  } finally {
    await f.close();
  }
}

/** Convert `src` (.doc) to a .docx at `outPath`. Throws with a message for the user when nothing can. */
export async function convertDocToDocx(src: string, outPath: string): Promise<DocConversion> {
  const kind = await sniff(src);
  if (kind === "zip") {
    // Already a .docx with the wrong extension: nothing to convert (the reader validates it).
    await copyFile(src, outPath);
    return { method: "copy", note: "这个 .doc 文件实际是 .docx 格式，已直接导入" };
  }
  if (kind === "unknown") throw new Error("这个文件不是有效的 Word 文档（.doc），可能已损坏或扩展名不对");
  const tmp = await mkdtemp(path.join(os.tmpdir(), "doc-studio-doc-"));
  const tried: string[] = [];
  try {
    const soffice = libreOffice();
    if (soffice) {
      try {
        await viaLibreOffice(soffice, src, outPath, tmp);
        return { method: "libreoffice", note: "已用 LibreOffice 把 .doc 转换为 .docx" };
      } catch (e) {
        tried.push(`LibreOffice：${(e as Error).message}`);
      }
    }
    if (process.platform === "win32") {
      try {
        const method = await viaCom(src, outPath, tmp);
        return { method, note: `已用${method === "word" ? " Word " : " WPS "}把 .doc 转换为 .docx` };
      } catch (e) {
        tried.push(`Word / WPS：${(e as Error).message}`);
      }
    }
    if (process.platform === "darwin") {
      const note =
        "已用 macOS 自带的转换器把 .doc 转换为 .docx：文字、表格、粗斜体、颜色和对齐会保留，标题样式、图片、底纹和自动编号可能丢失，请核对；需要完整保留时请在 Word / WPS 中另存为 .docx 后导入";
      try {
        // textutil reads tables but its .docx writer drops them: go through its HTML instead.
        const html = path.join(tmp, "doc.html");
        await run("/usr/bin/textutil", ["-convert", "html", "-encoding", "UTF-8", src, "-output", html]);
        const { htmlToBlocks } = await import("./html");
        const { createDocxFromBlocks } = await import("./create");
        await createDocxFromBlocks(await htmlToBlocks(await readFile(html, "utf8")), outPath);
        return { method: "textutil", note };
      } catch (e) {
        tried.push(`textutil（HTML）：${(e as Error).message}`);
      }
      try {
        await run("/usr/bin/textutil", ["-convert", "docx", src, "-output", outPath]);
        return { method: "textutil", note: note.replace("文字、表格、", "文字、").replace("图片、", "表格、图片、") };
      } catch (e) {
        tried.push(`textutil：${(e as Error).message}`);
      }
    }
    const why = tried.length ? `（${tried.join("；")}）` : "";
    throw new Error(
      process.platform === "win32"
        ? `无法转换这个 .doc 文件${why}。请安装 Word、WPS 或 LibreOffice，或在其中另存为 .docx 后导入`
        : `无法转换这个 .doc 文件${why}。请在 Word / WPS 中另存为 .docx 后导入，或安装 LibreOffice`,
    );
  } finally {
    await rm(tmp, { recursive: true, force: true });
  }
}
