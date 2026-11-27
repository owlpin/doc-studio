// Records the README demo: drives the real app in a hidden window (types prompts, sends,
// waits for the agent) and captures frames. Run via scripts/demo/make-demo.sh.
// Env: DEMO_DIR (frames + manifest out), DEMO_WORKSPACE, DEMO_DOC (path to the sample .xlsx),
//      DEMO_PROMPTS (JSON array). The model is the subscription signed in under Settings.
import { app } from "electron";
import { copyFileSync, mkdirSync, writeFileSync } from "node:fs";
import path from "node:path";

const dir = process.env.DEMO_DIR;
const prompts = JSON.parse(process.env.DEMO_PROMPTS ?? "[]");
const framesDir = path.join(dir, "frames");
mkdirSync(framesDir, { recursive: true });

// Isolated profile (layout, local storage) and workspace with the sample pre-imported.
app.setPath("userData", path.join(dir, "profile"));
const docId = "d_demo000000001";
const docDir = path.join(process.env.DEMO_WORKSPACE, "docs", docId);
mkdirSync(docDir, { recursive: true });
copyFileSync(process.env.DEMO_DOC, path.join(docDir, "file.xlsx"));
writeFileSync(
  path.join(docDir, "meta.json"),
  JSON.stringify({
    id: docId, name: path.basename(process.env.DEMO_DOC), format: "excel", ext: "xlsx", size: 0,
    createdAt: new Date().toISOString(), rootId: docId, source: { kind: "import", originalPath: process.env.DEMO_DOC },
  }),
);
process.env.DOC_STUDIO_WORKSPACE = process.env.DEMO_WORKSPACE;
process.env.DOC_STUDIO_HIDDEN = "1";
process.env.DOC_STUDIO_HASH = `#doc=${docId}`;

const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

app.on("browser-window-created", (_e, win) => {
  win.setContentSize(1280, 800);
  win.webContents.once("did-finish-load", () =>
    drive(win).catch((e) => {
      console.error("[demo] failed:", e);
      app.exit(1);
    }),
  );
});

async function drive(win) {
  const js = (code) => win.webContents.executeJavaScript(code);
  const frames = [];
  let phase = "hold";
  let capturing = true;
  await sleep(3000); // let the window render before the first frame
  const loop = (async () => {
    while (capturing) {
      const t = Date.now();
      const png = (await win.webContents.capturePage()).toPNG();
      const file = path.join(framesDir, `${String(frames.length).padStart(5, "0")}.png`);
      writeFileSync(file, png);
      frames.push({ file, t, phase });
      await sleep(Math.max(0, 250 - (Date.now() - t)));
    }
  })();

  const waitFor = async (expr, timeout) => {
    const end = Date.now() + timeout;
    while (Date.now() < end) {
      if (await js(expr)) return true;
      await sleep(250);
    }
    console.warn("[demo] timed out waiting for", expr);
    return false;
  };

  await sleep(2000); // show the imported sheet for a moment
  for (const prompt of prompts) {
    phase = "typing";
    for (let i = 1; i <= prompt.length; i++) {
      await js(`(() => {
        const ta = document.querySelector("textarea");
        Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value").set.call(ta, ${JSON.stringify(prompt)}.slice(0, ${i}));
        ta.dispatchEvent(new Event("input", { bubbles: true }));
      })()`);
      await sleep(55);
    }
    await sleep(500);
    await js(`document.querySelector('form button[type="submit"]').click()`);
    phase = "waiting";
    await waitFor(`document.querySelector("header")?.innerText.includes("处理中")`, 20_000);
    // Done: idle and the send button is back (the stop button replaces it while a turn is open).
    await waitFor(`document.querySelector("header")?.innerText.includes("空闲") && !!document.querySelector('form button[type="submit"]')`, 240_000);
    phase = "hold";
    await sleep(3500);
  }
  capturing = false;
  await loop;
  writeFileSync(path.join(dir, "frames.json"), JSON.stringify(frames));
  console.log(`[demo] captured ${frames.length} frames`);
  app.exit(0);
}

await import(new URL("../../dist/electron/main.mjs", import.meta.url).href);
