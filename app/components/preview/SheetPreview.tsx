import "@glideapps/glide-data-grid/dist/index.css";
import {
  DataEditor,
  GridCellKind,
  type GridCell,
  type GridColumn,
  type Item,
  type Theme,
} from "@glideapps/glide-data-grid";
import { useCallback, useMemo } from "react";
import { useIsDark } from "@/lib/useIsDark";

export type SheetData = {
  columns: string[];
  /** Row-major cell values as already-formatted display strings or primitives. */
  rows: unknown[][];
  widths?: number[];
};

const darkTheme: Partial<Theme> = {
  accentColor: "#8c96ff",
  accentLight: "rgba(202, 206, 255, 0.15)",
  textDark: "#ededed",
  textMedium: "#b8b8b8",
  textLight: "#a0a0a0",
  textBubble: "#ffffff",
  bgIconHeader: "#b8b8b8",
  fgIconHeader: "#000000",
  textHeader: "#a1a1a1",
  textHeaderSelected: "#000000",
  bgCell: "#171717",
  bgCellMedium: "#202020",
  bgHeader: "#1f1f1f",
  bgHeaderHasFocus: "#2a2a2a",
  bgHeaderHovered: "#2a2a2a",
  bgBubble: "#212121",
  bgBubbleSelected: "#000000",
  bgSearchResult: "#423c24",
  borderColor: "rgba(225,225,225,0.12)",
  drilldownBorder: "rgba(225,225,225,0.4)",
  linkColor: "#4F5DFF",
  headerFontStyle: "600 12px",
  baseFontStyle: "13px",
  fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif",
};

const lightTheme: Partial<Theme> = {
  headerFontStyle: "600 12px",
  baseFontStyle: "13px",
  fontFamily: "-apple-system, BlinkMacSystemFont, 'Segoe UI', 'PingFang SC', 'Microsoft YaHei UI', 'Microsoft YaHei', sans-serif",
};

/** Read-only, virtualized (canvas) preview of one sheet. Handles 100k+ rows. */
export default function SheetPreview({ data }: { data: SheetData }) {
  const dark = useIsDark();

  const columns = useMemo<GridColumn[]>(
    () => data.columns.map((title, i) => ({ id: String(i), title, width: data.widths?.[i] ?? 120 })),
    [data.columns, data.widths],
  );

  const getCellContent = useCallback(
    ([col, row]: Item): GridCell => {
      const value = data.rows[row]?.[col];
      if (typeof value === "number") {
        return {
          kind: GridCellKind.Number,
          data: value,
          displayData: value.toLocaleString(),
          allowOverlay: false,
          contentAlign: "right",
        };
      }
      const text = value == null ? "" : String(value);
      return { kind: GridCellKind.Text, data: text, displayData: text, allowOverlay: false };
    },
    [data.rows],
  );

  return (
    <DataEditor
      columns={columns}
      rows={data.rows.length}
      getCellContent={getCellContent}
      rowMarkers="number"
      smoothScrollX
      smoothScrollY
      getCellsForSelection
      theme={dark ? darkTheme : lightTheme}
      width="100%"
      height="100%"
    />
  );
}
