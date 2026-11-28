// Records the website demo: drives the real app in a hidden window (types prompts, sends, waits for the
// agent) and exports what happened as data (the site replays it as HTML, no video or gif):
// the conversation with when each part appeared and finished, the documents, and the sheet previews.
// Run via scripts/demo/make-demo.sh.
// Env: DEMO_OUT (demo.json), DEMO_DIR (profile), DEMO_WORKSPACE, DEMO_DOC (path to the sample .xlsx),
//      DEMO_PROMPTS (JSON array). The model is the one signed in under Settings.
import { app } from "electron";
import { copyFileSync, mkdirSync, writeFileSync } from "node:fs";
import path from "node:path";

const dir = process.env.DEMO_DIR;
const prompts = JSON.parse(process.env.DEMO_PROMPTS ?? "[]");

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
process.env.DOC_STUDIO_HASH = `#doc=${docId}&demo-record`;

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

// In the renderer: the conversation, with tool outputs cut down to what a card shows.
const READ_MESSAGES = `(() => {
  const trim = (v, d = 0) => {
    if (typeof v === "string") return v.length > 600 ? v.slice(0, 600) + "…" : v;
    if (Array.isArray(v)) return d > 4 ? undefined : v.slice(0, 24).map((x) => trim(x, d + 1));
    if (v && typeof v === "object") {
      if (d > 4) return undefined;
      const o = {};
      for (const [k, x] of Object.entries(v)) o[k] = trim(x, d + 1);
      return o;
    }
    return v;
  };
  return (window.__demoMessages ?? []).map((m) => ({
    role: m.role,
    parts: (m.parts ?? []).map((p) =>
      p.type === "tool"
        ? { type: "tool", name: p.name, kind: p.kind, label: p.label, state: p.state, output: p.state === "completed" ? trim(p.output) : undefined }
        : { type: p.type, text: p.text, state: p.state },
    ),
  }));
})()`;

// In the renderer: the documents and the first rows of each one's preview (with the draft's highlights).
const READ_DOCS = `(async () => {
  const ROWS = 24, COLS = 8;
  const docs = await window.docStudio.listDocs();
  const previews = {};
  for (const d of docs) {
    const p = await window.docStudio.preview(d.id).catch(() => null);
    if (!p || p.kind !== "excel") continue;
    const inWin = (r, c) => r < ROWS && c < COLS;
    previews[d.id] = {
      sheet: p.sheet,
      sheets: p.sheets.filter((s) => !s.hidden).map((s) => s.name),
      rowCount: p.rowCount,
      rows: p.rows.slice(0, ROWS).map((r) => r.slice(0, COLS)),
      mode: p.draft.mode,
      diff: p.diff && {
        changed: p.diff.changed.filter(([r, c]) => inWin(r, c)),
        changedCount: p.diff.changedCount,
        addedRows: p.diff.addedRows.filter((r) => r < ROWS),
        removedRows: p.diff.removedRows.filter((x) => x.at < ROWS).map((x) => ({ at: x.at, cells: x.cells.slice(0, COLS) })),
        removedRowCount: p.diff.removedRowCount,
      },
    };
  }
  let active = null;
  try { active = localStorage.getItem("doc-studio.lastDoc"); } catch {}
  return {
    active,
    docs: docs.map((d) => ({ id: d.id, name: d.name, rootId: d.rootId, parentIds: d.source?.parentIds ?? [], summary: d.source?.summary ?? null })),
    previews,
  };
})()`;

async function drive(win) {
  const js = (code) => win.webContents.executeJavaScript(code);
  const t0 = Date.now();
  const now = () => Date.now() - t0;

  // Each message part: when it first showed, when it was last seen changing, and its final content.
  const parts = new Map();
  let polling = true;
  const poll = (async () => {
    while (polling) {
      const messages = await js(READ_MESSAGES).catch(() => []);
      messages.forEach((m, mi) =>
        m.parts.forEach((p, pi) => {
          const key = `${mi}:${pi}`;
          const json = JSON.stringify(p);
          const seen = parts.get(key);
          if (!seen) parts.set(key, { mi, pi, role: m.role, start: now(), end: now(), json, part: p });
          else if (seen.json !== json) Object.assign(seen, { end: now(), json, part: p });
        }),
      );
      await sleep(250);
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

  await sleep(4000); // let the window and the preview render
  const snapshots = [{ at: "start", ...(await js(READ_DOCS)) }];
  const turns = [];
  for (const prompt of prompts) {
    for (let i = 1; i <= prompt.length; i++) {
      await js(`(() => {
        const ta = document.querySelector("textarea");
        Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, "value").set.call(ta, ${JSON.stringify(prompt)}.slice(0, ${i}));
        ta.dispatchEvent(new Event("input", { bubbles: true }));
      })()`);
      await sleep(20);
    }
    const sent = now();
    await js(`document.querySelector('form button[type="submit"]').click()`);
    // Started: the stop button replaces the send button while a turn is open; done when the send button is back.
    await waitFor(`!!document.querySelector('form button[aria-label="停止"]')`, 20_000);
    await waitFor(`!document.querySelector('form button[aria-label="停止"]') && !!document.querySelector('form button[type="submit"]')`, 300_000);
    await sleep(2500); // let previews and the document list catch up
    turns.push({ prompt, sent, done: now() });
    snapshots.push({ at: `turn${turns.length}`, ...(await js(READ_DOCS)) });
  }
  polling = false;
  await poll;

  const messages = [];
  for (const p of [...parts.values()].sort((a, b) => a.mi - b.mi || a.pi - b.pi)) {
    (messages[p.mi] ??= { role: p.role, parts: [] }).parts.push({ ...p.part, start: p.start, end: p.end });
  }
  const out = { recordedAt: new Date().toISOString(), turns, messages: messages.filter(Boolean), snapshots };
  writeFileSync(process.env.DEMO_OUT, JSON.stringify(out, null, 1));
  console.log(`[demo] ${turns.length} turns, ${out.messages.length} messages -> ${process.env.DEMO_OUT}`);
  app.exit(0);
}

await import(new URL("../../dist/electron/main.mjs", import.meta.url).href);
