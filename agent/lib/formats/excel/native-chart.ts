import type { ChartData, ChartType } from "../../chart-spec";
import { colLetter } from "./a1";
import type { Cell } from "./read";
import { parseXml, serialize, xmldom } from "../word/xml";

/**
 * Native Excel charts. ExcelJS can't create charts, so this adds the DrawingML parts to an
 * .xlsx it wrote: xl/charts/chartN.xml (the chart, with series referencing cell ranges and
 * cached values), xl/drawings/drawingN.xml (where it sits), their relationships, content types,
 * and a <drawing> element in the sheet. Charts are editable in Excel / WPS and follow the cells.
 */

export type NativeSeries = {
  name: string;
  /** Cell holding the series name, e.g. `'数据'!$B$1`. */
  nameRef: string;
  /** Values range (y values for scatter). */
  ref: string;
  values: (number | null)[];
};

export type NativeChart = {
  /** Sheet the chart is drawn on (must exist and have no drawing yet). */
  sheet: string;
  type: ChartType;
  title: string;
  /** Category labels (x values for scatter). */
  categories: { ref: string; values: (string | number | null)[] };
  series: NativeSeries[];
  /** Top-left cell (0-based) and size in columns / rows. */
  at: { col: number; row: number; cols?: number; rows?: number };
};

const NS = {
  main: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  pkg: "http://schemas.openxmlformats.org/package/2006/relationships",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
};
const REL = {
  drawing: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing",
  chart: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart",
};
const CT = {
  chart: "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
  drawing: "application/vnd.openxmlformats-officedocument.drawing+xml",
};

/** Worksheet children that must come after <drawing> (ECMA-376 CT_Worksheet order). */
const AFTER_DRAWING = new Set([
  "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
]);

const esc = (s: string) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");

/** `'Sheet name'!$A$1:$A$9` for a 0-based column and 1-based rows. */
export function rangeRef(sheet: string, col: number, row0: number, row1 = row0): string {
  const c = colLetter(col);
  const quoted = `'${sheet.replace(/'/g, "''")}'`;
  return row0 === row1 ? `${quoted}!$${c}$${row0}` : `${quoted}!$${c}$${row0}:$${c}$${row1}`;
}

/**
 * A chart's data laid out on its own sheet (header row, then one row per category or point) and
 * the native chart that plots it, placed to the right of the data.
 */
export function chartOnSheet(chart: ChartData, sheet: string): { rows: Cell[][]; chart: NativeChart } {
  if (chart.type === "scatter") {
    const pts = (chart.series[0]?.data ?? []) as [number, number][];
    const rows: Cell[][] = [[chart.xName, chart.yName], ...pts.map(([x, y]) => [x, y])];
    const last = Math.max(2, pts.length + 1);
    return {
      rows,
      chart: {
        sheet,
        type: "scatter",
        title: chart.title,
        categories: { ref: rangeRef(sheet, 0, 2, last), values: pts.map((p) => p[0]) },
        series: [{ name: chart.yName, nameRef: rangeRef(sheet, 1, 1), ref: rangeRef(sheet, 1, 2, last), values: pts.map((p) => p[1]) }],
        at: { col: 3, row: 0 },
      },
    };
  }
  const cats = chart.categories ?? [];
  const last = Math.max(2, cats.length + 1);
  const rows: Cell[][] = [
    [chart.xName, ...chart.series.map((s) => s.name)],
    ...cats.map((c, i) => [c, ...chart.series.map((s) => (s.data[i] as number | null) ?? null)]),
  ];
  return {
    rows,
    chart: {
      sheet,
      type: chart.type,
      title: chart.title,
      categories: { ref: rangeRef(sheet, 0, 2, last), values: cats },
      series: chart.series.map((s, i) => ({
        name: s.name,
        nameRef: rangeRef(sheet, i + 1, 1),
        ref: rangeRef(sheet, i + 1, 2, last),
        values: s.data as (number | null)[],
      })),
      at: { col: chart.series.length + 2, row: 0 },
    },
  };
}

function strCache(values: (string | number | null)[]): string {
  const pts = values.map((v, i) => (v === null ? "" : `<c:pt idx="${i}"><c:v>${esc(String(v))}</c:v></c:pt>`)).join("");
  return `<c:strCache><c:ptCount val="${values.length}"/>${pts}</c:strCache>`;
}

function numCache(values: (number | string | null)[]): string {
  const pts = values
    .map((v, i) => (typeof v === "number" && Number.isFinite(v) ? `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>` : ""))
    .join("");
  return `<c:numCache><c:formatCode>General</c:formatCode><c:ptCount val="${values.length}"/>${pts}</c:numCache>`;
}

const tx = (s: NativeSeries) => `<c:tx><c:strRef><c:f>${esc(s.nameRef)}</c:f>${strCache([s.name])}</c:strRef></c:tx>`;
const cat = (ch: NativeChart) => `<c:cat><c:strRef><c:f>${esc(ch.categories.ref)}</c:f>${strCache(ch.categories.values)}</c:strRef></c:cat>`;
const val = (s: NativeSeries) => `<c:val><c:numRef><c:f>${esc(s.ref)}</c:f>${numCache(s.values)}</c:numRef></c:val>`;

function axes(scatter: boolean): string {
  const common = (id: number, pos: string) =>
    `<c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="${pos}"/>`;
  const tail = (cross: number) =>
    `<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="autoZero"/>`;
  const x = scatter
    ? `<c:valAx>${common(1001, "b")}${tail(1002)}<c:crossBetween val="midCat"/></c:valAx>`
    : `<c:catAx>${common(1001, "b")}${tail(1002)}<c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`;
  const y = `<c:valAx>${common(1002, "l")}<c:majorGridlines/>${tail(1001)}<c:crossBetween val="${scatter ? "midCat" : "between"}"/></c:valAx>`;
  return x + y;
}

const AX_IDS = `<c:axId val="1001"/><c:axId val="1002"/>`;

function plot(ch: NativeChart): string {
  const sers = (body: (s: NativeSeries, i: number) => string) =>
    ch.series.map((s, i) => `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx(s)}${body(s, i)}</c:ser>`).join("");
  switch (ch.type) {
    case "bar":
      return `<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers(
        (s) => `<c:invertIfNegative val="0"/>${cat(ch)}${val(s)}`,
      )}<c:gapWidth val="80"/>${AX_IDS}</c:barChart>${axes(false)}`;
    case "line": {
      const marker = ch.categories.values.length <= 31 ? "" : `<c:marker><c:symbol val="none"/></c:marker>`;
      return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers(
        (s) => `${marker}${cat(ch)}${val(s)}<c:smooth val="0"/>`,
      )}<c:marker val="1"/>${AX_IDS}</c:lineChart>${axes(false)}`;
    }
    case "area":
      return `<c:areaChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers((s) => `${cat(ch)}${val(s)}`)}${AX_IDS}</c:areaChart>${axes(false)}`;
    case "pie":
      return `<c:doughnutChart><c:varyColors val="1"/>${sers((s) => `${cat(ch)}${val(s)}`)}<c:firstSliceAng val="0"/><c:holeSize val="50"/></c:doughnutChart>`;
    case "scatter":
      return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers(
        (s) =>
          `<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>` +
          `<c:xVal><c:numRef><c:f>${esc(ch.categories.ref)}</c:f>${numCache(ch.categories.values)}</c:numRef></c:xVal>` +
          `<c:yVal><c:numRef><c:f>${esc(s.ref)}</c:f>${numCache(s.values)}</c:numRef></c:yVal><c:smooth val="0"/>`,
      )}${AX_IDS}</c:scatterChart>${axes(true)}`;
  }
}

export function chartXml(ch: NativeChart): string {
  const title =
    `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr>` +
    `<a:r><a:rPr lang="zh-CN" sz="1400" b="1"/><a:t>${esc(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
  const legend = ch.series.length > 1 || ch.type === "pie" ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>` : "";
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<c:chartSpace xmlns:c="${NS.c}" xmlns:a="${NS.a}" xmlns:r="${NS.r}"><c:roundedCorners val="0"/>` +
    `<c:chart>${title}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot(ch)}</c:plotArea>${legend}` +
    `<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>`
  );
}

function anchorXml(ch: NativeChart, n: number, rid: string): string {
  const { col, row, cols = 9, rows = 20 } = ch.at;
  const pos = (c: number, r: number) => `<xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff>`;
  return (
    `<xdr:twoCellAnchor editAs="oneCell"><xdr:from>${pos(col, row)}</xdr:from><xdr:to>${pos(col + cols, row + rows)}</xdr:to>` +
    `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${n + 1}" name="${esc(`图表 ${n}`)}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
    `<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="${NS.c}">` +
    `<c:chart xmlns:c="${NS.c}" r:id="${rid}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
  );
}

const relsXml = (rels: { id: string; type: string; target: string }[]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="${NS.pkg}">` +
  rels.map((r) => `<Relationship Id="${r.id}" Type="${r.type}" Target="${r.target}"/>`).join("") +
  `</Relationships>`;

const relsPathOf = (part: string) => `${part.replace(/[^/]+$/, "")}_rels/${part.split("/").pop()}.rels`;

/** Add the charts to an .xlsx. Charts on the same sheet share one drawing. */
export async function addNativeCharts(xlsx: Buffer, charts: NativeChart[]): Promise<Buffer> {
  if (!charts.length) return xlsx;
  const JSZip = (await import("jszip")).default;
  const x = await xmldom();
  const parse = (s: string) => parseXml(x, s);
  const ser = (d: Node) => serialize(x, d);
  const zip = await JSZip.loadAsync(xlsx);
  const read = async (p: string) => {
    const f = zip.file(p);
    if (!f) throw new Error(`工作簿缺少 ${p}`);
    return f.async("string");
  };

  // Sheet name -> worksheet part.
  const wb = parse(await read("xl/workbook.xml"));
  const wbRels = parse(await read("xl/_rels/workbook.xml.rels"));
  const targets = new Map<string, string>();
  for (const r of Array.from(wbRels.getElementsByTagName("Relationship") as unknown as ArrayLike<Element>)) {
    const t = r.getAttribute("Target") ?? "";
    targets.set(r.getAttribute("Id") ?? "", t.startsWith("/") ? t.slice(1) : `xl/${t}`);
  }
  const sheetPart = new Map<string, string>();
  for (const s of Array.from(wb.getElementsByTagNameNS(NS.main, "sheet") as unknown as ArrayLike<Element>)) {
    const part = targets.get(s.getAttributeNS(NS.r, "id") ?? "");
    if (part) sheetPart.set(s.getAttribute("name") ?? "", part);
  }

  const used = (prefix: string) => {
    let n = 1;
    while (zip.file(`${prefix}${n}.xml`)) n++;
    return n;
  };
  let chartNo = used("xl/charts/chart");
  let drawingNo = used("xl/drawings/drawing");
  const overrides: { part: string; type: string }[] = [];

  const bySheet = new Map<string, NativeChart[]>();
  for (const ch of charts) bySheet.set(ch.sheet, [...(bySheet.get(ch.sheet) ?? []), ch]);

  for (const [sheet, list] of bySheet) {
    const part = sheetPart.get(sheet);
    if (!part) throw new Error(`工作表「${sheet}」不存在`);
    const ws = parse(await read(part));
    const root = ws.documentElement;
    if (root.getElementsByTagNameNS(NS.main, "drawing").length) throw new Error(`工作表「${sheet}」已有绘图对象，不能再插入图表`);

    const drawingPart = `xl/drawings/drawing${drawingNo++}.xml`;
    const anchors: string[] = [];
    const drawingRels: { id: string; type: string; target: string }[] = [];
    list.forEach((ch, i) => {
      const chartPart = `xl/charts/chart${chartNo++}.xml`;
      zip.file(chartPart, chartXml(ch));
      overrides.push({ part: chartPart, type: CT.chart });
      const rid = `rId${i + 1}`;
      drawingRels.push({ id: rid, type: REL.chart, target: `../charts/${chartPart.split("/").pop()}` });
      anchors.push(anchorXml(ch, i + 1, rid));
    });
    zip.file(
      drawingPart,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="${NS.xdr}" xmlns:a="${NS.a}" xmlns:r="${NS.r}">${anchors.join("")}</xdr:wsDr>`,
    );
    zip.file(relsPathOf(drawingPart), relsXml(drawingRels));
    overrides.push({ part: drawingPart, type: CT.drawing });

    // Sheet -> drawing relationship.
    const sheetRelsPath = relsPathOf(part);
    const sheetRels = parse((await zip.file(sheetRelsPath)?.async("string")) ?? `<Relationships xmlns="${NS.pkg}"/>`);
    const ids = new Set(Array.from(sheetRels.getElementsByTagName("Relationship") as unknown as ArrayLike<Element>).map((r) => r.getAttribute("Id")));
    let k = ids.size + 1;
    while (ids.has(`rId${k}`)) k++;
    const rel = sheetRels.createElementNS(NS.pkg, "Relationship");
    rel.setAttribute("Id", `rId${k}`);
    rel.setAttribute("Type", REL.drawing);
    rel.setAttribute("Target", `../drawings/${drawingPart.split("/").pop()}`);
    sheetRels.documentElement.appendChild(rel);
    zip.file(sheetRelsPath, ser(sheetRels));

    // <drawing r:id> in schema order.
    if (!root.getAttribute("xmlns:r")) root.setAttribute("xmlns:r", NS.r);
    const drawing = ws.createElementNS(NS.main, "drawing");
    drawing.setAttributeNS(NS.r, "r:id", `rId${k}`);
    let before: Node | null = null;
    for (let n = root.firstChild; n; n = n.nextSibling)
      if (n.nodeType === 1 && AFTER_DRAWING.has((n as Element).localName)) {
        before = n;
        break;
      }
    root.insertBefore(drawing, before);
    zip.file(part, ser(ws));
  }

  const ct = parse(await read("[Content_Types].xml"));
  for (const o of overrides) {
    const el = ct.createElementNS(ct.documentElement.namespaceURI, "Override");
    el.setAttribute("PartName", `/${o.part}`);
    el.setAttribute("ContentType", o.type);
    ct.documentElement.appendChild(el);
  }
  zip.file("[Content_Types].xml", ser(ct));
  return zip.generateAsync({ type: "nodebuffer", compression: "DEFLATE" });
}
