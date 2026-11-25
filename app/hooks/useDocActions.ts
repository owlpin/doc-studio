import { createContext, useContext } from "react";

export type DocActions = {
  openDoc: (docId: string) => void;
  saveDoc: (docId: string, sheet?: string) => void;
};

export const DocActionsContext = createContext<DocActions>({ openDoc: () => {}, saveDoc: () => {} });
export const useDocActions = () => useContext(DocActionsContext);
