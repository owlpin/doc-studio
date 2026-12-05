import { ExternalLink, Loader2, RefreshCw } from "lucide-react";
import { useId, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { bridge, type ApiProfileView, type ApiProviderView, type ModelOption, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { ModelCombo } from "./ModelCombo";
import { cleanIpcError, ModelSelect, Notice, type Result } from "./shared";

/**
 * Add an official API (no `profile`) or edit one. The key is typed here and sent to the main process once, which
 * keeps it in the OS keychain; it never comes back (editing shows only `sk-…a1b2`, and an empty field keeps it).
 */
export function ApiForm({
  providers,
  profile,
  initialProvider,
  onSaved,
  onCancel,
}: {
  providers: ApiProviderView[];
  profile?: ApiProfileView;
  /** The provider picked up front when adding (a chip on the empty list). */
  initialProvider?: string;
  onSaved: (view: SettingsView, id: string) => void;
  onCancel: () => void;
}) {
  const uid = useId();
  const [providerId, setProviderId] = useState(profile?.provider ?? initialProvider ?? providers[0]?.id ?? "custom");
  const provider = providers.find((p) => p.id === providerId) ?? providers[providers.length - 1]!;
  const custom = !provider.baseURL;
  const [name, setName] = useState(profile?.name ?? "");
  const [baseURL, setBaseURL] = useState(profile?.baseURL ?? "");
  const [key, setKey] = useState("");
  const [model, setModel] = useState(profile?.model ?? "");
  const [context, setContext] = useState(profile?.contextWindow ? String(profile.contextWindow) : "");
  const [models, setModels] = useState<ModelOption[] | null>(null);
  const [busy, setBusy] = useState<"models" | "save" | null>(null);
  const [result, setResult] = useState<Result | null>(null);
  /** Bumped when the provider changes: a model list still on its way belongs to the old one. */
  const listSeq = useRef(0);
  const suggestions = models ?? provider.models.map((m) => ({ id: m.id, name: m.id, context: m.context }));

  function pickProvider(id: string) {
    listSeq.current++;
    setProviderId(id);
    setModels(null);
    setModel("");
    setResult(null);
  }

  async function loadModels() {
    if (!bridge) return;
    const seq = ++listSeq.current;
    setBusy("models");
    setResult(null);
    try {
      const list = await bridge.apiModels({ provider: providerId, baseURL, key: key.trim() || undefined, id: profile?.id });
      if (seq !== listSeq.current) return;
      setModels(list);
      if (!model && list[0]) setModel(list[0].id);
      setResult({ ok: true, message: `获取到 ${list.length} 个模型` });
    } catch (e) {
      if (seq === listSeq.current) setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setBusy(null);
    }
  }

  async function save() {
    if (!bridge) return;
    setBusy("save");
    setResult(null);
    try {
      const { id, view } = await bridge.apiSave(
        {
          id: profile?.id,
          provider: providerId,
          name: name.trim(),
          baseURL,
          model: model.trim() || undefined,
          contextWindow: context.trim() ? Number(context) : undefined,
        },
        key.trim() || undefined,
      );
      onSaved(view, id);
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
      setBusy(null);
    }
  }

  const label = "w-20 shrink-0 text-xs text-muted-foreground";
  return (
    <section className="space-y-3 rounded-lg border border-primary/50 p-4">
      <div className="flex items-center gap-2">
        <div className="font-medium">{profile ? `编辑「${profile.name}」` : "添加官方 API"}</div>
        {provider.homepage && (
          <a
            href={provider.homepage}
            target="_blank"
            rel="noreferrer"
            className="ml-auto inline-flex items-center gap-1 text-xs text-muted-foreground hover:text-foreground"
          >
            获取 API Key <ExternalLink className="size-3" />
          </a>
        )}
      </div>

      <div className="space-y-2">
        <div className="flex items-center gap-2">
          <label htmlFor={`${uid}-provider`} className={label}>
            供应商
          </label>
          <ModelSelect id={`${uid}-provider`} value={providerId} disabled={Boolean(profile)} onChange={(e) => pickProvider(e.target.value)}>
            {providers.map((p) => (
              <option key={p.id} value={p.id}>
                {p.label}
              </option>
            ))}
          </ModelSelect>
        </div>

        <div className="flex items-center gap-2">
          <label htmlFor={`${uid}-name`} className={label}>
            名称
          </label>
          <Input id={`${uid}-name`} className="h-8" value={name} placeholder={provider.label} maxLength={60} onChange={(e) => setName(e.target.value)} />
        </div>

        <div className="flex items-center gap-2">
          <label htmlFor={`${uid}-url`} className={label}>
            Base URL
          </label>
          {custom ? (
            <Input
              id={`${uid}-url`}
              className="h-8 font-mono text-xs"
              value={baseURL}
              placeholder="https://api.example.com/v1"
              onChange={(e) => setBaseURL(e.target.value)}
            />
          ) : (
            <span id={`${uid}-url`} className="min-w-0 truncate font-mono text-xs text-muted-foreground">
              {provider.baseURL}
            </span>
          )}
        </div>

        <div className="flex items-center gap-2">
          <label htmlFor={`${uid}-key`} className={label}>
            API Key
          </label>
          <Input
            id={`${uid}-key`}
            className="h-8 font-mono text-xs"
            type="password"
            autoComplete="off"
            spellCheck={false}
            value={key}
            placeholder={profile ? `留空则不修改（当前 ${profile.keyHint}）` : "粘贴 API Key"}
            onChange={(e) => setKey(e.target.value)}
          />
        </div>

        <div className="flex items-center gap-2">
          <label htmlFor={`${uid}-model`} className={label}>
            模型
          </label>
          <ModelCombo
            id={`${uid}-model`}
            value={model}
            options={suggestions.map((m) => m.id)}
            placeholder={suggestions[0] ? `输入或选择，如 ${suggestions[0].id}` : "输入模型名"}
            onChange={setModel}
          />
          <Button
            variant="outline"
            size="sm"
            className="shrink-0"
            title="用 API Key 获取这家可用的模型"
            disabled={busy !== null || (!key.trim() && !profile) || (custom && !baseURL.trim())}
            onClick={() => void loadModels()}
          >
            <RefreshCw className={cn(busy === "models" && "animate-spin")} /> 获取列表
          </Button>
        </div>
        <p className="pl-22 text-[11px] text-muted-foreground">{provider.hint ?? "可从列表选择，也可以直接输入模型名"}</p>

        <div className="flex items-center gap-2">
          <label htmlFor={`${uid}-ctx`} className={label}>
            上下文窗口
          </label>
          <Input
            id={`${uid}-ctx`}
            className="h-8 w-40 text-xs"
            inputMode="numeric"
            value={context}
            placeholder="可选，如 128000"
            onChange={(e) => setContext(e.target.value.replace(/[^\d]/g, ""))}
          />
          <span className="text-[11px] text-muted-foreground">留空按模型默认</span>
        </div>
      </div>

      {result && <Notice {...result} />}
      <p className="text-[11px] text-muted-foreground">API Key 用系统钥匙串加密保存在本机，只用于调用该供应商的接口。</p>

      <div className="flex justify-end gap-2">
        <Button variant="ghost" size="sm" disabled={busy === "save"} onClick={onCancel}>
          取消
        </Button>
        <Button size="sm" disabled={busy !== null || (!profile && !key.trim()) || (custom && !baseURL.trim())} onClick={() => void save()}>
          {busy === "save" && <Loader2 className="animate-spin" />} 保存
        </Button>
      </div>
    </section>
  );
}
