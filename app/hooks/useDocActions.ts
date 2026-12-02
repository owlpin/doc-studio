import { createContext, useContext } from "react";
import type { DocMeta } from "@/lib/bridge";
import type { CellRef } from "@/lib/cell-ref";

export type DocActions = {
  openDoc: (docId: string) => void;
  saveDoc: (docId: string, sheet?: string) => void;
  /** Open in the desktop client (Word, Excel, WPS…); saves there come back as a new version. */
  openExternal: (docId: string) => void;
  /** Workspace documents (to show `@文件名` references in messages as links). */
  docs: DocMeta[];
  /** Go to the selection a reference token (`[汇总!A7:B10]`) in a message stands for; false when it is unknown. */
  revealToken: (token: string) => boolean;
  /** Go to a range (`销售!D2:D200`; no sheet: the one shown) in the spreadsheet open in the preview. */
  revealRange: (ref: CellRef) => void;
};

export const DocActionsContext = createContext<DocActions>({ openDoc: () => {}, saveDoc: () => {}, openExternal: () => {}, docs: [], revealToken: () => false, revealRange: () => {} });
export const useDocActions = () => useContext(DocActionsContext);
