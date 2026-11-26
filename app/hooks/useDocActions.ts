import { createContext, useContext } from "react";
import type { DocMeta } from "@/lib/bridge";

export type DocActions = {
  openDoc: (docId: string) => void;
  saveDoc: (docId: string, sheet?: string) => void;
  /** Open in the desktop client (Word, Excel, WPS…); saves there come back as a new version. */
  openExternal: (docId: string) => void;
  /** Workspace documents (to show `@文件名` references in messages as links). */
  docs: DocMeta[];
};

export const DocActionsContext = createContext<DocActions>({ openDoc: () => {}, saveDoc: () => {}, openExternal: () => {}, docs: [] });
export const useDocActions = () => useContext(DocActionsContext);
