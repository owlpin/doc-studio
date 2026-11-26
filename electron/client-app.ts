// The desktop app a document opens in (its name and icon), for the "open in client" button.
import { app, nativeImage } from "electron";
import { execFile } from "node:child_process";
import { mkdtemp, rm } from "node:fs/promises";
import os from "node:os";
import path from "node:path";

export type ClientApp = { name: string | null; icon: string | null };

// macOS: ask LaunchServices for the default app of the file and read its display name; write
// the app's icon (NSWorkspace, which also resolves asset-catalog icons that Electron's
// getFileIcon returns as a blank placeholder) to argv[1] as PNG.
const DEFAULT_APP_JXA = `
ObjC.import("AppKit");
function run(argv) {
  const u = $.NSWorkspace.sharedWorkspace.URLForApplicationToOpenURL($.NSURL.fileURLWithPath(argv[0]));
  if (!u || u.isNil()) return "";
  const p = u.path.js;
  const b = $.NSBundle.bundleWithPath(p);
  const pick = (k) => {
    const v = b.localizedInfoDictionary.objectForKey(k);
    const w = v.isNil() ? b.infoDictionary.objectForKey(k) : v;
    return w.isNil() ? "" : w.js;
  };
  const img = $.NSWorkspace.sharedWorkspace.iconForFile(p);
  const bmp = $.NSBitmapImageRep.imageRepWithData(img.TIFFRepresentation);
  bmp.representationUsingTypeProperties($.NSBitmapImageFileTypePNG, $()).writeToFileAtomically(argv[1], true);
  return JSON.stringify({ path: p, name: pick("CFBundleDisplayName") || pick("CFBundleName") || $.NSFileManager.defaultManager.displayNameAtPath(p).js });
}`;

/** One lookup per extension per run (the default app rarely changes while the app is open). */
const cache = new Map<string, Promise<ClientApp | null>>();

export function clientAppFor(filePath: string, ext: string): Promise<ClientApp | null> {
  const key = ext.toLowerCase();
  let hit = cache.get(key);
  if (!hit) {
    hit = lookup(filePath).catch(() => null);
    cache.set(key, hit);
  }
  return hit;
}

async function lookup(filePath: string): Promise<ClientApp | null> {
  if (process.platform === "darwin") {
    const dir = await mkdtemp(path.join(os.tmpdir(), "doc-studio-icon-"));
    try {
      const iconFile = path.join(dir, "icon.png");
      const out = await new Promise<string>((resolve, reject) =>
        execFile("osascript", ["-l", "JavaScript", "-e", DEFAULT_APP_JXA, filePath, iconFile], { timeout: 8000 }, (err, stdout) =>
          err ? reject(err) : resolve(stdout.trim()),
        ),
      );
      if (!out) return null;
      const { name } = JSON.parse(out) as { path: string; name: string };
      const icon = nativeImage.createFromPath(iconFile);
      // 64px: crisp at 16–32 CSS px on Retina, a few KB as a data URL.
      return { name: name || null, icon: icon.isEmpty() ? null : icon.resize({ width: 64, height: 64, quality: "best" }).toDataURL() };
    } finally {
      await rm(dir, { recursive: true, force: true });
    }
  }
  // Windows / Linux: the file type's icon is the associated app's; its name isn't exposed.
  const icon = await app.getFileIcon(filePath, { size: "normal" });
  return { name: null, icon: icon.isEmpty() ? null : icon.toDataURL() };
}
