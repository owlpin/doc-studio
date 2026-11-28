import { useEffect, useState } from "react";
import { bridge, type UpdateState } from "@/lib/bridge";

/** The auto-update state, kept current by the main process. */
export function useUpdate(): UpdateState {
  const [state, setState] = useState<UpdateState>({ status: bridge ? "idle" : "disabled" });
  useEffect(() => {
    if (!bridge) return;
    let live = true;
    void bridge.updates.getState().then((s) => live && setState(s));
    const off = bridge.updates.onState(setState);
    return () => {
      live = false;
      off();
    };
  }, []);
  return state;
}

/** Restart into the downloaded update (asks first: running conversations stop), or open the download link (macOS). */
export function installUpdate(state: UpdateState) {
  if (!bridge) return;
  if (state.status === "downloaded" && !window.confirm(`重启 Doc Studio 并安装 ${state.version}？正在进行的对话会被中断。`)) return;
  void bridge.updates.install();
}
