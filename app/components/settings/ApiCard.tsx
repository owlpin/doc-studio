import { KeyRound, Loader2, Pencil, PlugZap, Plus, Trash2 } from "lucide-react";
import { useEffect, useState } from "react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { bridge, type ApiProfileView, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { ApiForm } from "./ApiForm";
import { ActiveMark, cleanIpcError, CurrentBadge, GroupHeader, Notice, type Result, sourceCardClass, sourceCardId } from "./shared";

/** The official APIs the user added with an API key, on the model page under the other sources. */
export function ApiSection({ view, onChanged }: { view: SettingsView; onChanged: (v?: SettingsView) => void }) {
  /** The form: "new", or the id of the profile being edited. */
  const [editing, setEditing] = useState<string | null>(null);
  /** The provider to preselect in the "new" form. */
  const [newProvider, setNewProvider] = useState<string | undefined>(undefined);
  const add = (provider?: string) => {
    setNewProvider(provider);
    setEditing("new");
  };
  return (
    <div className="space-y-3">
      <GroupHeader
        title={
          <>
            官方 API
            <Badge variant="secondary" className="h-5 bg-primary/10 px-1.5 text-[10px] font-normal text-primary">
              推荐
            </Badge>
          </>
        }
        description="用自己在 DeepSeek、通义千问等平台申请的 API Key，请求直接发给供应商，不经过我们的服务器，费用由供应商结算。"
        action={
          editing === null &&
          view.apis.length > 0 && (
            <Button variant="outline" size="sm" className="shrink-0" onClick={() => add()}>
              <Plus /> 添加 API
            </Button>
          )
        }
      />
      {editing === "new" && (
        <ApiForm
          providers={view.apiProviders}
          initialProvider={newProvider}
          onCancel={() => setEditing(null)}
          onSaved={(v) => {
            setEditing(null);
            onChanged(v);
          }}
        />
      )}
      {view.apis.map((p) =>
        editing === p.id ? (
          <ApiForm
            key={p.id}
            providers={view.apiProviders}
            profile={p}
            onCancel={() => setEditing(null)}
            onSaved={(v) => {
              setEditing(null);
              onChanged(v);
            }}
          />
        ) : (
          <ApiCard key={p.id} profile={p} active={view.active === p.source} onEdit={() => setEditing(p.id)} onChanged={onChanged} />
        ),
      )}
      {view.apis.length === 0 && editing === null && (
        <div
          role="button"
          tabIndex={0}
          className="group cursor-pointer space-y-2.5 rounded-lg border border-dashed p-4 transition-colors hover:border-primary/50 hover:bg-muted/30"
          onClick={() => add()}
          onKeyDown={(e) => {
            if (e.key === "Enter" || e.key === " ") {
              e.preventDefault();
              add();
            }
          }}
        >
          <div className="flex items-center gap-1.5 text-sm font-medium">
            <Plus className="size-4 text-muted-foreground group-hover:text-primary" /> 添加 API Key
          </div>
          <div className="flex flex-wrap gap-1.5">
            {view.apiProviders.map((p) => (
              <button
                key={p.id}
                type="button"
                className="rounded-full border bg-background px-2.5 py-0.5 text-xs text-muted-foreground transition-colors hover:border-primary/50 hover:text-foreground"
                onClick={(e) => {
                  e.stopPropagation();
                  add(p.id);
                }}
              >
                {p.label}
              </button>
            ))}
          </div>
        </div>
      )}
    </div>
  );
}

function ApiCard({
  profile: p,
  active,
  onEdit,
  onChanged,
}: {
  profile: ApiProfileView;
  active: boolean;
  onEdit: () => void;
  onChanged: (v?: SettingsView) => void;
}) {
  const [busy, setBusy] = useState<"test" | "use" | "remove" | null>(null);
  const [result, setResult] = useState<Result | null>(null);
  const [confirmRemove, setConfirmRemove] = useState(false);
  // Another source took over: the "已切换…" notice no longer holds.
  useEffect(() => {
    if (!active) setResult(null);
  }, [active]);

  async function run(kind: NonNullable<typeof busy>, fn: () => Promise<Result | void>) {
    if (!bridge) return;
    setBusy(kind);
    setResult(null);
    try {
      const r = await fn();
      if (r) setResult(r);
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setBusy(null);
    }
  }

  const use = () =>
    run("use", async () => {
      onChanged(await bridge!.setActive(p.source, p.model ?? ""));
      return { ok: true, message: `已切换，下一条消息起使用「${p.name}」` };
    });

  return (
    <section id={sourceCardId(p.source)} className={sourceCardClass(active)}>
      <div className="flex items-center gap-2">
        <ActiveMark active={active} onSelect={p.model ? () => void use() : undefined} disabled={busy !== null} />
        <div className="min-w-0 truncate font-medium">{p.name}</div>
        {p.name !== p.providerLabel && (
          <Badge variant="secondary" className="h-5 px-1.5 text-[10px] font-normal text-muted-foreground">
            {p.providerLabel}
          </Badge>
        )}
        {active && (
          <span className="ml-auto">
            <CurrentBadge />
          </span>
        )}
      </div>

      <div className="grid grid-cols-[auto_1fr] gap-x-3 gap-y-1 text-xs">
        <span className="text-muted-foreground">模型</span>
        <span className={cn("truncate font-mono", !p.model && "text-destructive")}>{p.model ?? "未选择"}</span>
        <span className="text-muted-foreground">API Key</span>
        <span className="flex items-center gap-1 font-mono">
          <KeyRound className="size-3 text-muted-foreground" />
          {p.keyHint || "—"}
        </span>
        {p.provider === "custom" && (
          <>
            <span className="text-muted-foreground">Base URL</span>
            <span className="truncate font-mono" title={p.baseURL}>
              {p.baseURL}
            </span>
          </>
        )}
      </div>

      <div className="flex flex-wrap justify-end gap-2">
        {confirmRemove ? (
          <span className="mr-auto flex items-center gap-1">
            <Button
              variant="destructive"
              size="sm"
              disabled={busy !== null}
              onClick={() => void run("remove", async () => onChanged(await bridge!.apiRemove(p.id)))}
            >
              {busy === "remove" && <Loader2 className="animate-spin" />} 确认删除
            </Button>
            <Button variant="ghost" size="sm" onClick={() => setConfirmRemove(false)}>
              取消
            </Button>
          </span>
        ) : (
          <Button variant="ghost" size="sm" className="mr-auto" disabled={busy !== null} onClick={() => setConfirmRemove(true)}>
            <Trash2 /> 删除
          </Button>
        )}
        <Button variant="ghost" size="sm" disabled={busy !== null} onClick={onEdit}>
          <Pencil /> 编辑
        </Button>
        <Button
          variant="outline"
          size="sm"
          disabled={busy !== null || !p.model}
          onClick={() => void run("test", () => bridge!.testSubscription(p.source, p.model ?? ""))}
        >
          {busy === "test" ? <Loader2 className="animate-spin" /> : <PlugZap />} 测试连接
        </Button>
        {!active && (
          <Button
            size="sm"
            disabled={busy !== null || !p.model}
            onClick={() => void use()}
          >
            {busy === "use" && <Loader2 className="animate-spin" />} 设为当前
          </Button>
        )}
      </div>

      {result && <Notice {...result} />}
    </section>
  );
}
