import { existsSync } from "node:fs";
import { readFile } from "node:fs/promises";
import { createRequire } from "node:module";
import path from "node:path";
import { chartOption } from "./chart-option";
import type { ChartData } from "./chart-spec";

/**
 * Charts as PNG images (for Word reports): ECharts renders the chart to SVG on the server, and
 * resvg (WebAssembly, no native module) rasterizes it with a CJK font found on this computer.
 * Returns null when that isn't possible (no CJK font, wasm failed to load), so callers fall
 * back to the chart's data table instead of failing.
 */

/** Logical size, in CSS pixels: about two-thirds of the screen size, so labels stay readable at page width. */
export const CHART_IMAGE = { width: 640, height: 360, scale: 2.5 } as const;

/** System fonts with Chinese glyphs, most preferred first. resvg falls back to whichever loaded font has a glyph. */
function fontCandidates(): string[] {
  const env = process.env.DOC_STUDIO_CHART_FONT?.trim();
  const win = path.join(process.env.WINDIR ?? "C:\\Windows", "Fonts");
  return [
    ...(env ? [env] : []),
    // macOS
    "/System/Library/Fonts/Hiragino Sans GB.ttc",
    "/System/Library/Fonts/STHeiti Medium.ttc",
    "/System/Library/Fonts/STHeiti Light.ttc",
    "/System/Library/Fonts/PingFang.ttc",
    "/Library/Fonts/Arial Unicode.ttf",
    // Windows
    path.join(win, "msyh.ttc"),
    path.join(win, "msyh.ttf"),
    path.join(win, "simhei.ttf"),
    path.join(win, "simsun.ttc"),
    // Linux
    "/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/google-noto-cjk/NotoSansCJK-Regular.ttc",
    "/usr/share/fonts/truetype/wqy/wqy-microhei.ttc",
  ];
}

type Renderer = { render: (svg: string) => Buffer };
let renderer: Promise<Renderer | null> | undefined;

async function loadRenderer(): Promise<Renderer | null> {
  const fontPath = fontCandidates().find((p) => existsSync(p));
  if (!fontPath) return null;
  try {
    const mod = (await import("@resvg/resvg-wasm")) as typeof import("@resvg/resvg-wasm") & { default?: typeof import("@resvg/resvg-wasm") };
    const { initWasm, Resvg } = mod.default ?? mod;
    const wasmPath = createRequire(import.meta.url).resolve("@resvg/resvg-wasm/index_bg.wasm");
    await initWasm(await readFile(wasmPath));
    const font = new Uint8Array(await readFile(fontPath));
    return {
      render: (svg) =>
        Buffer.from(
          new Resvg(svg, {
            fitTo: { mode: "zoom", value: CHART_IMAGE.scale },
            background: "white",
            font: { fontBuffers: [font], loadSystemFonts: false },
          })
            .render()
            .asPng(),
        ),
    };
  } catch {
    return null;
  }
}

/** The chart as a PNG (`CHART_IMAGE.width`×`height` at `scale`× resolution), or null if charts can't be rendered here. */
export async function renderChartPng(chart: ChartData): Promise<Buffer | null> {
  // DOC_STUDIO_CHART_IMAGES=0 turns chart pictures off (reports then carry the data tables).
  if (process.env.DOC_STUDIO_CHART_IMAGES === "0") return null;
  renderer ??= loadRenderer();
  const r = await renderer;
  if (!r) return null;
  const echarts = await import("echarts");
  const inst = echarts.init(null, null, { renderer: "svg", ssr: true, width: CHART_IMAGE.width, height: CHART_IMAGE.height });
  try {
    inst.setOption({ ...chartOption(chart), animation: false, backgroundColor: "#ffffff" });
    return r.render(inst.renderToSVGString());
  } catch {
    return null;
  } finally {
    inst.dispose();
  }
}
