import { createContext, useContext } from "react";
import type { DocMeta } from "@/lib/bridge";

export type DocActions = {
  openDoc: (docId: string) => void;
  saveDoc: (docId: string, sheet?: string) => void;
  /** Open in the desktop client (Word, Excel, WPS…); saves there come back as a new version. */
  openExternal: (docId: string) => void;
  /** Workspace documents (to show `@文件名` references in messages as links). */
  docs: DocMeta[];
  /** Go to the selection a reference token (`[汇总!A7:B10]`) in a message stands for; false when it is unknown. */
  revealToken: (token: string) => boolean;
};

export const DocActionsContext = createContext<DocActions>({ openDoc: () => {}, saveDoc: () => {}, openExternal: () => {}, docs: [], revealToken: () => false });
export const useDocActions = () => useContext(DocActionsContext);
