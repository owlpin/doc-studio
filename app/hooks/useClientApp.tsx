import { ExternalLink } from "lucide-react";
import { useEffect, useState } from "react";
import { bridge, type DocMeta } from "@/lib/bridge";
import { cn } from "@/lib/utils";

type ClientApp = { name: string | null; icon: string | null };

/** Per extension: every .xlsx opens in the same app. */
const cache = new Map<string, Promise<ClientApp | null>>();

/** The desktop app a document opens in (name and icon), once known. */
export function useClientApp(doc: Pick<DocMeta, "id" | "ext"> | null | undefined): ClientApp | null {
  const [app, setApp] = useState<ClientApp | null>(null);
  const ext = doc?.ext.toLowerCase();
  const id = doc?.id;
  useEffect(() => {
    setApp(null);
    if (!bridge || !ext || !id) return;
    let hit = cache.get(ext);
    if (!hit) {
      hit = bridge.clientApp(id).catch(() => null);
      cache.set(ext, hit);
    }
    let live = true;
    void hit.then((a) => live && setApp(a));
    return () => {
      live = false;
    };
  }, [ext, id]);
  return app;
}

/** "用 WPS Office 打开" when the app is known. */
export function clientAppLabel(app: ClientApp | null): string {
  return app?.name ? `用 ${app.name} 打开` : "在客户端中打开";
}

/** The app's icon, or a generic "open externally" icon until (or unless) it's known. */
export function ClientAppIcon({ app, className }: { app: ClientApp | null; className?: string }) {
  if (app?.icon) return <img src={app.icon} alt="" draggable={false} className={cn("size-4 shrink-0", className)} />;
  return <ExternalLink className={className} />;
}
