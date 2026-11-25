// macOS dev only: show the product name (not "Electron") in the Dock, menu bar and ⌘-Tab.
// `npm run dev` launches node_modules/electron/dist/Electron.app, whose name comes from its
// Info.plist — app.setName() can't change it. Patch the plist, then re-sign ad hoc because
// editing Info.plist invalidates the bundle signature. Idempotent; re-applied after reinstalls.
import { execFileSync } from "node:child_process";
import { existsSync, readFileSync } from "node:fs";
import path from "node:path";

if (process.platform !== "darwin") process.exit(0);

const { productName } = JSON.parse(readFileSync("package.json", "utf8"));
const appDir = path.join("node_modules", "electron", "dist", "Electron.app");
const plist = path.join(appDir, "Contents", "Info.plist");
if (!existsSync(plist)) process.exit(0);

const read = (key) => {
  try {
    return execFileSync("/usr/libexec/PlistBuddy", ["-c", `Print :${key}`, plist], { encoding: "utf8" }).trim();
  } catch {
    return undefined;
  }
};
const set = (key, value) => {
  const cmd = read(key) === undefined ? `Add :${key} string ${value}` : `Set :${key} ${value}`;
  execFileSync("/usr/libexec/PlistBuddy", ["-c", cmd, plist]);
};

if (read("CFBundleName") === productName && read("CFBundleDisplayName") === productName) process.exit(0);
set("CFBundleName", productName);
set("CFBundleDisplayName", productName);
execFileSync("codesign", ["--force", "--deep", "--sign", "-", appDir], { stdio: "ignore" });
console.log(`dev Electron.app renamed to "${productName}"`);
