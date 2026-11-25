import { Loader2 } from "lucide-react";
import { useEffect, useState } from "react";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogFooter, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { bridge, type SettingsView } from "@/lib/bridge";

export function SettingsDialog({ open, onOpenChange }: { open: boolean; onOpenChange: (v: boolean) => void }) {
  const [view, setView] = useState<SettingsView | null>(null);
  const [apiKey, setApiKey] = useState("");
  const [model, setModel] = useState("");
  const [saving, setSaving] = useState(false);
  const [error, setError] = useState<string | null>(null);

  useEffect(() => {
    if (!open || !bridge) return;
    setApiKey("");
    setError(null);
    void bridge.getSettings().then((v) => {
      setView(v);
      setModel(v.model);
    });
  }, [open]);

  async function save(patch: { apiKey?: string | null; model?: string }) {
    if (!bridge) return;
    setSaving(true);
    setError(null);
    try {
      setView(await bridge.saveSettings(patch));
      setApiKey("");
      if (patch.apiKey === undefined) onOpenChange(false);
    } catch (e) {
      setError((e as Error).message);
    } finally {
      setSaving(false);
    }
  }

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="sm:max-w-md">
        <DialogHeader>
          <DialogTitle>设置</DialogTitle>
          <DialogDescription>API Key 使用系统钥匙串加密保存在本机，仅发送给模型提供商。</DialogDescription>
        </DialogHeader>
        {!bridge ? (
          <p className="text-sm text-muted-foreground">请在 Doc Studio 桌面应用中修改设置。</p>
        ) : (
          <div className="space-y-4">
            <div className="space-y-1.5">
              <Label htmlFor="apikey">Anthropic API Key</Label>
              <div className="flex gap-2">
                <Input
                  id="apikey"
                  type="password"
                  autoComplete="off"
                  placeholder={view?.hasApiKey ? "已设置（输入新值以替换）" : "sk-ant-…"}
                  value={apiKey}
                  onChange={(e) => setApiKey(e.target.value)}
                />
                <Button variant="secondary" disabled={!apiKey.trim() || saving} onClick={() => void save({ apiKey })}>
                  保存
                </Button>
              </div>
              <p className="text-xs text-muted-foreground">
                {view?.apiKeySource === "settings"
                  ? "当前使用：本应用保存的 Key。"
                  : view?.apiKeySource === "environment"
                    ? "当前使用：环境变量 ANTHROPIC_API_KEY。"
                    : "尚未配置，Agent 无法调用模型。"}
                {view?.apiKeySource === "settings" && (
                  <button type="button" className="ml-1 underline" onClick={() => void save({ apiKey: null })}>
                    清除
                  </button>
                )}
              </p>
            </div>
            <div className="space-y-1.5">
              <Label htmlFor="model">模型</Label>
              <Input id="model" placeholder="默认（claude-sonnet-5）" value={model} onChange={(e) => setModel(e.target.value)} />
            </div>
            {view?.isDev && (
              <p className="rounded-md bg-muted px-3 py-2 text-xs text-muted-foreground">
                开发模式下 Agent 由 <code>eve dev</code> 运行，读取项目的 <code>.env.local</code>，这里的设置在生产模式（npm start）生效。
              </p>
            )}
            <p className="truncate text-xs text-muted-foreground" title={view?.workspace}>
              工作区：{view?.workspace}
            </p>
            {error && <p className="text-sm text-destructive">{error}</p>}
          </div>
        )}
        <DialogFooter>
          <Button variant="outline" onClick={() => onOpenChange(false)}>
            关闭
          </Button>
          {bridge && (
            <Button disabled={saving} onClick={() => void save({ model })}>
              {saving && <Loader2 className="animate-spin" />} 保存并重启 Agent
            </Button>
          )}
        </DialogFooter>
      </DialogContent>
    </Dialog>
  );
}
