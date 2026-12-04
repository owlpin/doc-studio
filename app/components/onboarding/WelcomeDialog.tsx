import { BarChart3, FileText, Loader2, LogIn, Sparkles, Wand2 } from "lucide-react";
import { useState } from "react";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { PRIVACY_URL } from "../../../electron/links";

const FEATURES = [
  { Icon: BarChart3, color: "text-green-600", title: "分析表格", body: "问一句话就能统计、出图、生成分析报告，数字都是算出来的，不靠猜" },
  { Icon: Wand2, color: "text-violet-600", title: "整理数据", body: "去空格、去重、统一格式、透视汇总，一句话搞定" },
  { Icon: FileText, color: "text-blue-600", title: "写改文档", body: "概括、润色、改错、翻译 Word，或者从零写一篇" },
] as const;

/**
 * First launch: what the app does, then a way in — samples, own files, or the tour. Closing it
 * (Esc, ×) counts as skipping.
 */
export function WelcomeDialog({
  open,
  needsModel,
  onSignIn,
  onTrySamples,
  onImport,
  onTour,
  onSkip,
}: {
  open: boolean;
  /** Nothing signed in yet: offer that first. */
  needsModel: boolean;
  onSignIn: () => void;
  /** Rejects with a message to show. */
  onTrySamples: () => Promise<void>;
  onImport: () => void;
  onTour: () => void;
  onSkip: () => void;
}) {
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  async function trySamples() {
    setBusy(true);
    setError(null);
    try {
      await onTrySamples();
    } catch (e) {
      setError((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
    } finally {
      setBusy(false);
    }
  }

  return (
    <Dialog open={open} onOpenChange={(o) => !o && !busy && onSkip()}>
      <DialogContent className="sm:max-w-lg">
        <DialogHeader>
          <DialogTitle className="text-xl">欢迎使用 Doc Studio</DialogTitle>
          <DialogDescription>用对话处理 Excel 和 Word。AI 改了哪里都会标出来，你点「保存」之前，电脑上的原文件不会被改动。</DialogDescription>
        </DialogHeader>

        <div className="grid gap-2">
          {FEATURES.map(({ Icon, color, title, body }) => (
            <div key={title} className="flex items-start gap-3 rounded-lg border bg-muted/40 px-3 py-2.5">
              <Icon className={`mt-0.5 size-5 shrink-0 ${color}`} />
              <div className="min-w-0">
                <div className="text-sm font-medium">{title}</div>
                <div className="text-xs text-muted-foreground">{body}</div>
              </div>
            </div>
          ))}
        </div>

        {needsModel && (
          <div className="flex items-center gap-3 rounded-lg border border-primary/30 bg-primary/5 px-3 py-2.5 text-sm">
            <div className="min-w-0 flex-1">
              <div className="font-medium">第一步：接入模型</div>
              <div className="text-xs text-muted-foreground">推荐添加 DeepSeek、通义千问等官方 API Key；也可以先登录 Owlpin Gateway 测试账号体验。</div>
            </div>
            <Button size="sm" className="shrink-0" onClick={onSignIn} disabled={busy}>
              <LogIn /> 去设置
            </Button>
          </div>
        )}

        {error && <p className="text-sm text-destructive">{error}</p>}

        <div className="flex flex-wrap items-center gap-2 pt-1">
          <Button onClick={() => void trySamples()} disabled={busy}>
            {busy ? <Loader2 className="animate-spin" /> : <Sparkles />} 用示例试试
          </Button>
          <Button variant="outline" onClick={onImport} disabled={busy}>
            导入我的文件
          </Button>
          <Button variant="ghost" onClick={onTour} disabled={busy}>
            看看怎么用
          </Button>
          <Button variant="ghost" className="ml-auto text-muted-foreground" onClick={onSkip} disabled={busy}>
            跳过
          </Button>
        </div>

        <p className="text-[11px] leading-snug text-muted-foreground">
          你的文件保存在本机；向 AI 提问时，问题和相关的文档内容会发给你选择的模型服务处理。使用即表示你同意
          <a href={PRIVACY_URL} target="_blank" rel="noreferrer" className="mx-0.5 underline underline-offset-2 hover:text-foreground">
            《隐私政策》和《用户协议》
          </a>
          。
        </p>
      </DialogContent>
    </Dialog>
  );
}
