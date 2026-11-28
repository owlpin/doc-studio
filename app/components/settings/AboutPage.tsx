import { FolderOpen } from "lucide-react";
import { Button } from "@/components/ui/button";
import { bridge, type SettingsView } from "@/lib/bridge";

export function AboutPage({ view }: { view: SettingsView }) {
  return (
    <>
      <dl className="divide-y rounded-lg border text-sm">
        <Row label="版本">
          <span className="tabular-nums">{view.appVersion}</span>
          {view.isDev && <span className="ml-2 text-xs text-muted-foreground">（开发模式）</span>}
        </Row>
        <Row label="文档目录">
          <div className="flex items-start gap-2">
            <code className="min-w-0 flex-1 text-xs break-all text-muted-foreground">{view.workspace}</code>
            <Button variant="ghost" size="sm" className="-my-1 h-7 shrink-0" onClick={() => void bridge?.revealWorkspace()}>
              <FolderOpen /> 打开
            </Button>
          </div>
        </Row>
        <Row label="登录信息">
          <code className="text-xs break-all text-muted-foreground">{view.settingsPath}</code>
        </Row>
      </dl>
      <p className="text-[11px] leading-snug text-muted-foreground">
        登录信息仅保存在本机（仅当前用户可读）。切换模型后下一条消息即生效，无需重启。
      </p>
    </>
  );
}

function Row({ label, children }: { label: string; children: React.ReactNode }) {
  return (
    <div className="flex gap-4 px-4 py-3">
      <dt className="w-16 shrink-0 text-muted-foreground">{label}</dt>
      <dd className="min-w-0 flex-1">{children}</dd>
    </div>
  );
}
