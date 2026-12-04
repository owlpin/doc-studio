import { ArrowDownToLine, Check, Copy, ExternalLink, FileArchive, FolderOpen, Loader2, RefreshCw, RotateCw } from "lucide-react";
import { useState } from "react";
import { Button } from "@/components/ui/button";
import { installUpdate, useUpdate } from "@/hooks/useUpdate";
import { bridge, type SettingsView } from "@/lib/bridge";
import { feedbackUrl, HELP_URL, PRIVACY_URL } from "../../../electron/links";

/** Where users reach the developer (feedback, buying credits). */
const CONTACT_EMAIL = "moxxo@qq.com";

export function AboutPage({ view }: { view: SettingsView }) {
  return (
    <>
      <dl className="divide-y rounded-lg border text-sm">
        <Row label="版本">
          <span className="tabular-nums">{view.appVersion}</span>
          {view.isDev && <span className="ml-2 text-xs text-muted-foreground">（开发模式）</span>}
        </Row>
        <Row label="更新">
          <UpdateRow />
        </Row>
        <Row label="帮助中心">
          <div className="flex items-start gap-2">
            <span className="min-w-0 flex-1 text-muted-foreground">使用教程和常见问题</span>
            <Button asChild variant="ghost" size="sm" className="-my-1 h-7 shrink-0">
              <a href={HELP_URL} target="_blank" rel="noreferrer">
                <ExternalLink /> 打开
              </a>
            </Button>
          </div>
        </Row>
        <Row label="隐私与协议">
          <div className="flex items-start gap-2">
            <span className="min-w-0 flex-1 text-muted-foreground">文件和数据去了哪里，以及使用约定</span>
            <Button asChild variant="ghost" size="sm" className="-my-1 h-7 shrink-0">
              <a href={PRIVACY_URL} target="_blank" rel="noreferrer">
                <ExternalLink /> 打开
              </a>
            </Button>
          </div>
        </Row>
        <Row label="联系我们">
          <ContactRow />
        </Row>
        <Row label="意见反馈">
          <div className="flex items-start gap-2">
            <span className="min-w-0 flex-1 text-muted-foreground">遇到问题或有建议，欢迎告诉我们</span>
            <Button asChild variant="ghost" size="sm" className="-my-1 h-7 shrink-0">
              <a href={feedbackUrl(view.appVersion, view.system)} target="_blank" rel="noreferrer">
                <ExternalLink /> 填写反馈
              </a>
            </Button>
          </div>
        </Row>
        <Row label="诊断信息">
          <DiagnosticsRow />
        </Row>
        <Row label="日志">
          <div className="flex items-start gap-2">
            <code className="min-w-0 flex-1 text-xs break-all text-muted-foreground">{view.logsPath}</code>
            <Button variant="ghost" size="sm" className="-my-1 h-7 shrink-0" onClick={() => void bridge?.revealLogs()}>
              <FolderOpen /> 打开
            </Button>
          </div>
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

function UpdateRow() {
  const state = useUpdate();
  const check = () => void bridge?.updates.check();
  const text =
    state.status === "disabled"
      ? "开发模式下不检查更新"
      : state.status === "store"
        ? "由 Microsoft Store 自动更新"
        : state.status === "checking"
          ? "正在检查…"
          : state.status === "not-available"
            ? "已是最新版本"
            : state.status === "downloading"
              ? `正在下载 ${state.version} · ${state.percent}%`
              : state.status === "downloaded"
                ? `新版本 ${state.version} 已下载，重启后完成更新`
                : state.status === "manual"
                  ? `发现新版本 ${state.version}，请下载安装包覆盖安装`
                  : state.status === "error"
                    ? `检查更新失败：${state.message}`
                    : "自动检查新版本";
  return (
    <div className="flex items-start gap-2">
      <span className={state.status === "error" ? "min-w-0 flex-1 break-words text-destructive" : "min-w-0 flex-1 text-muted-foreground"}>
        {text}
      </span>
      {state.status === "downloaded" || state.status === "manual" ? (
        <Button size="sm" className="-my-1 h-7 shrink-0" onClick={() => installUpdate(state)}>
          {state.status === "manual" ? (
            <>
              <ArrowDownToLine /> 前往下载
            </>
          ) : (
            <>
              <RotateCw /> 重启更新
            </>
          )}
        </Button>
      ) : (
        state.status !== "disabled" && state.status !== "store" && (
          <Button
            variant="ghost"
            size="sm"
            className="-my-1 h-7 shrink-0"
            disabled={state.status === "checking" || state.status === "downloading"}
            onClick={check}
          >
            {state.status === "checking" || state.status === "downloading" ? <Loader2 className="animate-spin" /> : <RefreshCw />} 检查更新
          </Button>
        )
      )}
    </div>
  );
}

function DiagnosticsRow() {
  const [state, setState] = useState<{ busy?: boolean; saved?: string; error?: string }>({});
  const run = async () => {
    setState({ busy: true });
    try {
      const saved = await bridge?.exportDiagnostics();
      setState(saved ? { saved } : {});
    } catch (e) {
      setState({ error: (e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, "") });
    }
  };
  return (
    <div className="flex items-start gap-2">
      <span className={state.error ? "min-w-0 flex-1 break-words text-destructive" : "min-w-0 flex-1 text-muted-foreground"}>
        {state.error
          ? `导出失败：${state.error}`
          : state.saved
            ? "已导出，填写反馈时把这个 zip 作为附件上传"
            : "出问题时导出日志和系统信息，附在反馈里。不包含文档、对话和账号密钥"}
      </span>
      <Button variant="ghost" size="sm" className="-my-1 h-7 shrink-0" disabled={state.busy} onClick={() => void run()}>
        {state.busy ? <Loader2 className="animate-spin" /> : <FileArchive />} 导出
      </Button>
    </div>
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

function ContactRow() {
  const [copied, setCopied] = useState(false);
  const copy = async () => {
    try {
      await navigator.clipboard.writeText(CONTACT_EMAIL);
      setCopied(true);
      setTimeout(() => setCopied(false), 1500);
    } catch {
      // clipboard unavailable: the number stays selectable
    }
  };
  return (
    <div className="flex items-start gap-2">
      <span className="min-w-0 flex-1 text-muted-foreground select-text">
        邮箱：<span className="text-foreground">{CONTACT_EMAIL}</span>
      </span>
      <Button variant="ghost" size="sm" className="-my-1 h-7 shrink-0" onClick={() => void copy()}>
        {copied ? <Check /> : <Copy />} {copied ? "已复制" : "复制"}
      </Button>
    </div>
  );
}
