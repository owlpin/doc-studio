import { app, BrowserWindow, net, protocol, shell } from "electron";
import path from "node:path";
import { pathToFileURL } from "node:url";
import { DocumentStore } from "../agent/lib/document-store";
import { APP_NAME, workspaceRoot } from "../agent/lib/paths";
import { startEve, type EveServer } from "./eve-process";
import { registerIpc, watchDocs } from "./ipc";
import { eveEnv } from "./settings";

app.setName(APP_NAME);

// Bundled to dist/electron/main.mjs; the project root is two levels up.
const projectRoot = path.resolve(import.meta.dirname, "..", "..");
const rendererDir = path.join(projectRoot, "dist", "renderer");
const devUrl = process.env.DOC_STUDIO_DEV_URL; // set by `npm run dev`
const smoke = process.env.DOC_STUDIO_SMOKE === "1"; // `npm run smoke`: headless end-to-end check

// One workspace for both processes. In dev, `eve dev` (started by Vite) computes the
// same default path from agent/lib/paths.ts.
const workspace = workspaceRoot();
const store = new DocumentStore(workspace);

// Production: renderer is served from app://doc-studio/, and /eve/* on that origin is
// proxied to the local eve server with the bearer token attached. The renderer stays
// same-origin with the agent and never sees the token.
protocol.registerSchemesAsPrivileged([
  { scheme: "app", privileges: { standard: true, secure: true, supportFetchAPI: true, stream: true } },
]);

// The eve server keeps durable session/workflow state under <cwd>/.eve. Packaged apps
// are read-only, so use userData there. Unpackaged, use .eve-runtime/ rather than the
// project root: `eve dev` owns <root>/.eve and can't verify queue messages from this server.
const eveCwd = app.isPackaged ? path.join(app.getPath("userData"), "eve-runtime") : path.join(projectRoot, ".eve-runtime");

let eve: EveServer | null = null;
let eveStarting: Promise<EveServer> | null = null;

function launchEve() {
  eveStarting = startEve({ projectRoot, cwd: eveCwd, env: eveEnv(workspace) });
  return eveStarting.then((s) => (eve = s));
}

async function restartEve() {
  if (devUrl) return; // `eve dev` is owned by Vite; it reads .env.local
  const old = eve;
  eve = null;
  await old?.stop();
  await launchEve();
}

function registerAppProtocol() {
  protocol.handle("app", async (request) => {
    const url = new URL(request.url);
    if (url.pathname.startsWith("/eve/")) {
      const server = eve ?? (await eveStarting);
      if (!server) return new Response("eve server unavailable", { status: 503 });
      const headers = new Headers(request.headers);
      headers.set("authorization", `Bearer ${server.token}`);
      const hasBody = !["GET", "HEAD"].includes(request.method);
      return net.fetch(`${server.baseUrl}${url.pathname}${url.search}`, {
        method: request.method,
        headers,
        body: hasBody ? request.body : undefined,
        // @ts-expect-error -- required by fetch for streaming request bodies
        duplex: hasBody ? "half" : undefined,
      });
    }
    // Static renderer files, SPA fallback to index.html. Block path traversal.
    const rel = decodeURIComponent(url.pathname).replace(/^\/+/, "") || "index.html";
    const file = path.resolve(rendererDir, rel);
    if (!file.startsWith(rendererDir + path.sep)) return new Response("Forbidden", { status: 403 });
    const res = await net.fetch(pathToFileURL(file).toString()).catch(() => null);
    if (res && res.ok) return res;
    return net.fetch(pathToFileURL(path.join(rendererDir, "index.html")).toString());
  });
}

function createWindow() {
  const win = new BrowserWindow({
    show: !smoke,
    width: 1360,
    height: 860,
    minWidth: 900,
    minHeight: 560,
    title: APP_NAME,
    titleBarStyle: "hiddenInset",
    webPreferences: {
      preload: path.join(import.meta.dirname, "preload.cjs"),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  });
  // Never navigate the app window away; open http(s) links in the system browser.
  const openExternal = (url: string) => /^https?:\/\//.test(url) && void shell.openExternal(url);
  win.webContents.setWindowOpenHandler(({ url }) => {
    openExternal(url);
    return { action: "deny" };
  });
  win.webContents.on("will-navigate", (event, url) => {
    if (!url.startsWith(devUrl ?? "app://doc-studio/")) {
      event.preventDefault();
      openExternal(url);
    }
  });
  win.loadURL((devUrl ?? "app://doc-studio/") + (process.env.DOC_STUDIO_HASH ?? ""));
  if (smoke) win.webContents.once("did-finish-load", () => void runSmoke(win));
}

// From inside the renderer: health, create a session, read the stream until the
// turn settles. Proves app:// proxy + token auth + NDJSON streaming end to end.
async function runSmoke(win: BrowserWindow) {
  const result = await win.webContents
    .executeJavaScript(
      `(async () => {
      const out = { title: document.title, root: !!document.getElementById("root"), bridge: typeof window.docStudio?.listDocs };
      out.docs = (await window.docStudio.listDocs()).length;
      out.health = (await fetch("/eve/v1/health")).status;
      const created = await (await fetch("/eve/v1/session", {
        method: "POST", headers: { "content-type": "application/json" },
        body: JSON.stringify({ message: "ping" }),
      })).json();
      out.session = created.ok;
      const res = await fetch("/eve/v1/session/" + created.sessionId + "/stream");
      const reader = res.body.getReader(); const dec = new TextDecoder();
      let buf = "", types = [];
      while (true) {
        const { done, value } = await reader.read(); if (done) break;
        buf += dec.decode(value, { stream: true });
        const lines = buf.split("\\n"); buf = lines.pop();
        for (const line of lines) { try { for (const f of JSON.parse(line).facts ?? []) types.push(f.type); } catch {} }
        if (types.includes("turn.settled")) { reader.cancel(); break; }
      }
      out.events = [...new Set(types)];
      await new Promise((r) => setTimeout(r, 1500)); // let the UI settle for the screenshot
      return out;
    })()`,
    )
    .catch((e: unknown) => ({ error: String(e) }));
  console.log("[SMOKE]", JSON.stringify(result));
  if (process.env.DOC_STUDIO_SMOKE_SHOT) {
    const { writeFile } = await import("node:fs/promises");
    await writeFile(process.env.DOC_STUDIO_SMOKE_SHOT, (await win.webContents.capturePage()).toPNG());
  }
  const ok = !("error" in result) && result.session && result.events?.includes("turn.settled");
  app.exit(ok ? 0 : 1);
}

app.whenReady().then(async () => {
  registerIpc({ store, isDev: Boolean(devUrl), onSettingsChanged: restartEve });
  await watchDocs(store);
  if (!devUrl) {
    registerAppProtocol();
    try {
      await launchEve();
    } catch (error) {
      console.error("[doc-studio] failed to start eve:", error);
      app.exit(1);
      return;
    }
  }
  createWindow();
  app.on("activate", () => BrowserWindow.getAllWindows().length === 0 && createWindow());
});

app.on("window-all-closed", () => {
  if (process.platform !== "darwin") app.quit();
});
app.on("will-quit", () => void eve?.stop());
