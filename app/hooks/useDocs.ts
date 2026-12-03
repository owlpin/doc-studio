import { useCallback, useEffect, useRef, useState } from "react";
import { bridge, type DocMeta } from "@/lib/bridge";

export type DraftSummary = Record<string, { changes: number }>;

/** Workspace documents (+ which have unsaved drafts), refreshed when the main process reports changes. */
export function useDocs() {
  const [docs, setDocs] = useState<DocMeta[]>([]);
  const [drafts, setDrafts] = useState<DraftSummary>({});
  /** The list has been read at least once (an empty list before that means nothing). */
  const [loaded, setLoaded] = useState(false);
  // Changes come in bursts and reading the list takes a while: only the latest request's answer is
  // shown, so an earlier one arriving late can't put an older list back.
  const seq = useRef({ docs: 0, drafts: 0 });
  const refresh = useCallback(async () => {
    if (!bridge) return;
    const n = ++seq.current.docs;
    const list = await bridge.listDocs();
    if (n !== seq.current.docs) return;
    setDocs(list);
    setLoaded(true);
  }, []);
  const refreshDrafts = useCallback(async () => {
    if (!bridge) return;
    const n = ++seq.current.drafts;
    const summary = await bridge.drafts.summary();
    if (n === seq.current.drafts) setDrafts(summary);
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
  return { docs, drafts, refresh, loaded };
}
