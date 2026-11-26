import { useCallback, useEffect, useState } from "react";
import { bridge, type DocMeta } from "@/lib/bridge";

export type DraftSummary = Record<string, { changes: number; pending: number }>;

/** Workspace documents (+ which have unsaved drafts), refreshed when the main process reports changes. */
export function useDocs() {
  const [docs, setDocs] = useState<DocMeta[]>([]);
  const [drafts, setDrafts] = useState<DraftSummary>({});
  const refresh = useCallback(async () => {
    if (bridge) setDocs(await bridge.listDocs());
  }, []);
  const refreshDrafts = useCallback(async () => {
    if (bridge) setDrafts(await bridge.drafts.summary());
  }, []);
  useEffect(() => {
    void refresh();
    void refreshDrafts();
    const offDocs = bridge?.onDocsChanged(() => {
      void refresh();
      void refreshDrafts();
    });
    const offDrafts = bridge?.drafts.onChanged(() => void refreshDrafts());
    return () => {
      offDocs?.();
      offDrafts?.();
    };
  }, [refresh, refreshDrafts]);
  return { docs, drafts, refresh };
}
