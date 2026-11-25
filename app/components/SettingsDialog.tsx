import { CheckCircle2, Loader2, PlugZap, XCircle } from "lucide-react";
import { useEffect, useMemo, useState } from "react";
import { GROUP_LABEL, PRESETS, presetById, type ProviderPreset } from "../../agent/lib/model-presets";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { bridge, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";

type Form = { baseURL: string; apiKey: string; model: string; contextWindow: string };
type Result = { ok: boolean; message: string };

export function SettingsDialog({ open, onOpenChange }: { open: boolean; onOpenChange: (v: boolean) => void }) {
  const [view, setView] = useState<SettingsView | null>(null);
  const [selected, setSelected] = useState("anthropic");
  const [form, setForm] = useState<Form>({ baseURL: "", apiKey: "", model: "", contextWindow: "" });
  const [busy, setBusy] = useState<"test" | "save" | null>(null);
  const [result, setResult] = useState<Result | null>(null);

  useEffect(() => {
    if (!open || !bridge) return;
    void bridge.getSettings().then((v) => {
      setView(v);
      setSelected(knownProvider(v.activeProvider));
    });
  }, [open]);

  const preset = presetById(selected) ?? presetById("anthropic")!;
  const saved = view?.providers[selected];
  // Placeholders show what applies when a field is left empty: distributor preset, else built-in default.
  const fallbackBaseURL = saved?.preset.baseURL ?? preset.baseURL;
  const fallbackModel = saved?.preset.model ?? preset.defaultModel;
  const fallbackCtx = saved?.preset.contextWindow ?? preset.contextWindow;

  // Load the selected provider's saved values into the form.
  useEffect(() => {
    setForm({
      baseURL: saved?.baseURL ?? "",
      apiKey: "",
      model: saved?.model ?? "",
      contextWindow: saved?.contextWindow ? String(saved.contextWindow) : "",
    });
    setResult(null);
  }, [selected, view]); // eslint-disable-line react-hooks/exhaustive-deps

  const patch = () => ({
    baseURL: form.baseURL,
    model: form.model,
    contextWindow: form.contextWindow ? Number(form.contextWindow) : null,
    ...(form.apiKey.trim() ? { apiKey: form.apiKey.trim() } : {}),
  });

  async function test() {
    if (!bridge) return;
    setBusy("test");
    setResult(null);
    try {
      setResult(await bridge.testProvider(selected, patch()));
    } finally {
      setBusy(null);
    }
  }

  async function save(activate: boolean) {
    if (!bridge) return;
    setBusy("save");
    setResult(null);
    try {
      setView(await bridge.saveProvider(selected, patch(), activate));
      setResult({ ok: true, message: activate ? `已保存，下一条消息起使用「${preset.label}」` : "已保存" });
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setBusy(null);
    }
  }

  async function resetToPreset() {
    if (!bridge) return;
    const v = await bridge.resetToPreset();
    setView(v);
    setSelected(knownProvider(v.activeProvider));
    setResult({ ok: true, message: "已恢复为预置配置" });
  }

  async function clearKey() {
    if (!bridge) return;
    setView(await bridge.saveProvider(selected, { apiKey: null }, false));
  }

  const groups = useMemo(() => {
    const out = new Map<ProviderPreset["group"], ProviderPreset[]>();
    for (const p of PRESETS) out.set(p.group, [...(out.get(p.group) ?? []), p]);
    return [...out.entries()];
  }, []);

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="grid-cols-1 gap-0 overflow-hidden p-0 sm:max-w-3xl">
        <DialogHeader className="border-b px-6 py-4">
          <DialogTitle>模型设置</DialogTitle>
          <DialogDescription className="break-words">
            {view?.activeSummary ? (
              <>当前使用：{view.activeSummary}</>
            ) : (
              <span className="text-destructive">{view?.activeError ?? "加载中…"}</span>
            )}
          </DialogDescription>
        </DialogHeader>

        {!bridge ? (
          <p className="p-6 text-sm text-muted-foreground">请在 Doc Studio 桌面应用中修改设置。</p>
        ) : (
          <div className="flex h-[min(480px,70vh)] min-w-0">
            {/* Provider list */}
            <nav className="w-56 shrink-0 overflow-y-auto border-r bg-muted/30 p-2">
              {groups.map(([group, presets]) => (
                <div key={group} className="mb-2">
                  <div className="px-2 py-1 text-[11px] font-medium text-muted-foreground">{GROUP_LABEL[group]}</div>
                  {presets.map((p) => {
                    const configured = view?.providers[p.id]?.hasKey || (!p.needsKey && view?.providers[p.id]);
                    return (
                      <button
                        key={p.id}
                        type="button"
                        onClick={() => setSelected(p.id)}
                        className={cn(
                          "flex w-full items-center gap-2 rounded-md px-2 py-1.5 text-left text-sm hover:bg-accent",
                          selected === p.id && "bg-background font-medium shadow-xs",
                        )}
                      >
                        <span className="min-w-0 flex-1 truncate" title={p.label}>
                          {p.label}
                        </span>
                        {view?.activeProvider === p.id ? (
                          <Badge className="h-5 px-1.5 text-[10px]">使用中</Badge>
                        ) : view?.presetProvider === p.id ? (
                          <Badge variant="outline" className="h-5 px-1.5 text-[10px]">预置</Badge>
                        ) : configured ? (
                          <span className="size-1.5 rounded-full bg-emerald-500" title="已配置" />
                        ) : null}
                      </button>
                    );
                  })}
                </div>
              ))}
            </nav>

            {/* Provider form */}
            <div className="flex min-w-0 flex-1 flex-col">
              <div className="flex-1 space-y-4 overflow-y-auto px-6 py-5">
                <div>
                  <div className="font-medium">{preset.label}</div>
                  <p className="text-xs text-muted-foreground">
                    {preset.kind === "anthropic"
                      ? "Anthropic Messages API 格式"
                      : preset.kind === "google"
                        ? "Google Generative AI 格式"
                        : preset.kind === "openai"
                          ? "OpenAI 官方 API"
                          : "OpenAI Chat Completions 兼容格式"}
                    {preset.hint ? `。${preset.hint}` : ""}
                  </p>
                </div>

                <Field
                  label={`Base URL${preset.requiresBaseURL && !fallbackBaseURL ? " *" : "（可选，用于中转/代理）"}`}
                  htmlFor="baseURL"
                >
                  <Input
                    id="baseURL"
                    placeholder={
                      saved?.preset.baseURL
                        ? `${saved.preset.baseURL}（预置）`
                        : preset.baseURL || (preset.requiresBaseURL ? "https://…/v1" : "留空使用官方地址")
                    }
                    value={form.baseURL}
                    onChange={(e) => setForm({ ...form, baseURL: e.target.value })}
                  />
                </Field>

                {preset.needsKey && (
                  <Field label={`API Key${saved?.keySource === "preset" ? "" : " *"}`} htmlFor="apiKey">
                    <Input
                      id="apiKey"
                      type="password"
                      autoComplete="off"
                      placeholder={
                        saved?.keySource === "user"
                          ? `已保存 ${saved.keyPreview}（输入新值以替换）`
                          : saved?.keySource === "preset"
                            ? "使用预置 Key（输入新值以替换）"
                            : "粘贴 API Key"
                      }
                      value={form.apiKey}
                      onChange={(e) => setForm({ ...form, apiKey: e.target.value })}
                    />
                    {saved?.keySource === "user" && (
                      <button type="button" className="text-xs text-muted-foreground underline" onClick={() => void clearKey()}>
                        清除我保存的 Key
                      </button>
                    )}
                  </Field>
                )}

                <div className="grid grid-cols-[1fr_160px] gap-3">
                  <Field label={`模型${fallbackModel ? "" : " *"}`} htmlFor="model">
                    <Input
                      id="model"
                      placeholder={
                        saved?.preset.model ? `${saved.preset.model}（预置）` : preset.defaultModel || "模型 ID，如 claude-sonnet-5 / gpt-4o"
                      }
                      value={form.model}
                      onChange={(e) => setForm({ ...form, model: e.target.value })}
                    />
                  </Field>
                  <Field label="上下文窗口（tokens）" htmlFor="ctx">
                    <Input
                      id="ctx"
                      inputMode="numeric"
                      placeholder={String(fallbackCtx)}
                      value={form.contextWindow}
                      onChange={(e) => setForm({ ...form, contextWindow: e.target.value.replace(/\D/g, "") })}
                    />
                  </Field>
                </div>
                <p className="text-xs text-muted-foreground">模型需要支持工具调用（function calling），否则 Agent 无法读取表格。</p>

                {result && (
                  <div
                    className={cn(
                      "flex items-start gap-2 rounded-md border px-3 py-2 text-xs break-all",
                      result.ok ? "border-emerald-500/40 text-emerald-700 dark:text-emerald-400" : "border-destructive/40 text-destructive",
                    )}
                  >
                    {result.ok ? <CheckCircle2 className="mt-px size-3.5 shrink-0" /> : <XCircle className="mt-px size-3.5 shrink-0" />}
                    {result.message}
                  </div>
                )}
              </div>

              <div className="space-y-2 border-t px-6 py-3">
                <p className="text-[11px] leading-snug break-all text-muted-foreground">
                  Key 仅保存在本机 {view?.settingsPath}（仅当前用户可读）。保存后下一条消息即生效，无需重启。
                </p>
                <div className="flex flex-wrap justify-end gap-2">
                {view?.presetProvider && (
                  <Button variant="ghost" size="sm" className="mr-auto" disabled={busy !== null} onClick={() => void resetToPreset()}>
                    恢复预置
                  </Button>
                )}
                <Button variant="outline" size="sm" disabled={busy !== null} onClick={() => void test()}>
                  {busy === "test" ? <Loader2 className="animate-spin" /> : <PlugZap />} 测试连接
                </Button>
                <Button variant="secondary" size="sm" disabled={busy !== null} onClick={() => void save(false)}>
                  保存
                </Button>
                <Button size="sm" disabled={busy !== null} onClick={() => void save(true)}>
                  {busy === "save" && <Loader2 className="animate-spin" />} 保存并使用
                </Button>
                </div>
              </div>
            </div>
          </div>
        )}
      </DialogContent>
    </Dialog>
  );
}

/** A provider id from settings/defaults that may be stale or mistyped -> a selectable one. */
function knownProvider(id: string | undefined): string {
  return id && presetById(id) ? id : "anthropic";
}

function Field({ label, htmlFor, children }: { label: string; htmlFor: string; children: React.ReactNode }) {
  return (
    <div className="space-y-1.5">
      <Label htmlFor={htmlFor} className="text-xs">
        {label}
      </Label>
      {children}
    </div>
  );
}

/** "Error invoking remote method 'x': Error: msg" -> "msg" */
function cleanIpcError(e: unknown): string {
  return String((e as Error).message ?? e).replace(/^Error invoking remote method '[^']+': (Error: )?/, "");
}
