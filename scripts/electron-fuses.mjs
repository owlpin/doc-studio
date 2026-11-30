// electron-builder afterPack hook: flips Electron's fuses in the packaged binary (before it is signed).
// - RunAsNode off: ELECTRON_RUN_AS_NODE can't turn the app into a plain node (the eve server is started with
//   utilityProcess.fork, which doesn't need it).
// - NODE_OPTIONS and --inspect/--inspect-brk ignored: no code injection or debugger through the command line/env.
// - Cookies encrypted with the OS keychain; file:// pages get no extra privileges (the renderer is app://).
// Asar integrity / OnlyLoadAppFromAsar stay off: the app is packaged without asar (electron-builder.yml).
import path from "node:path";
import { FuseV1Options, FuseVersion, flipFuses } from "@electron/fuses";

/** @param {import("electron-builder").AfterPackContext} context */
export default async function afterPack(context) {
  const { appOutDir, electronPlatformName, packager } = context;
  const name = packager.appInfo.productFilename;
  const binary =
    electronPlatformName === "darwin" || electronPlatformName === "mas"
      ? path.join(appOutDir, `${name}.app`, "Contents", "MacOS", name)
      : electronPlatformName === "win32"
        ? path.join(appOutDir, `${name}.exe`)
        : path.join(appOutDir, packager.executableName);
  await flipFuses(binary, {
    version: FuseVersion.V1,
    // Flipping invalidates the signature; arm64 macOS won't run an unsigned binary (unsigned `dist:dir` builds).
    resetAdHocDarwinSignature: electronPlatformName === "darwin",
    [FuseV1Options.RunAsNode]: false,
    [FuseV1Options.EnableCookieEncryption]: true,
    [FuseV1Options.EnableNodeOptionsEnvironmentVariable]: false,
    [FuseV1Options.EnableNodeCliInspectArguments]: false,
    [FuseV1Options.GrantFileProtocolExtraPrivileges]: false,
  });
  console.log(`  • flipped Electron fuses  file=${path.relative(process.cwd(), binary)}`);
}
