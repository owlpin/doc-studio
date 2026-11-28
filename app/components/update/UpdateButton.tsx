import { ArrowDownToLine, RotateCw } from "lucide-react";
import { Button } from "@/components/ui/button";
import { installUpdate, useUpdate } from "@/hooks/useUpdate";

/** Shown in the document list's footer once a new version is ready (Windows) or available to download (macOS). */
export function UpdateButton() {
  const state = useUpdate();
  if (state.status !== "downloaded" && state.status !== "manual") return null;
  return (
    <div className="px-2 pb-2">
      <Button
      variant="secondary"
      size="sm"
      className="w-full justify-start text-xs"
      title={state.status === "manual" ? "在浏览器中下载新版本安装包" : "重启后即完成更新"}
      onClick={() => installUpdate(state)}
    >
      {state.status === "manual" ? <ArrowDownToLine /> : <RotateCw />}
      新版本 {state.version}
      <span className="ml-auto text-muted-foreground">{state.status === "manual" ? "前往下载" : "重启更新"}</span>
      </Button>
    </div>
  );
}
