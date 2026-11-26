import { createContext, useContext } from "react";

export type DocActions = {
  openDoc: (docId: string) => void;
  saveDoc: (docId: string, sheet?: string) => void;
  /** Open in the desktop client (Word, Excel, WPS…); saves there come back as a new version. */
  openExternal: (docId: string) => void;
};

export const DocActionsContext = createContext<DocActions>({ openDoc: () => {}, saveDoc: () => {}, openExternal: () => {} });
export const useDocActions = () => useContext(DocActionsContext);
