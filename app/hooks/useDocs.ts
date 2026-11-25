import { useCallback, useEffect, useState } from "react";
import { bridge, type DocMeta } from "@/lib/bridge";

/** Workspace documents, refreshed when the main process reports changes (imports or tool output). */
export function useDocs() {
  const [docs, setDocs] = useState<DocMeta[]>([]);
  const refresh = useCallback(async () => {
    if (bridge) setDocs(await bridge.listDocs());
  }, []);
  useEffect(() => {
    void refresh();
    return bridge?.onDocsChanged(() => void refresh());
  }, [refresh]);
  return { docs, refresh };
}
