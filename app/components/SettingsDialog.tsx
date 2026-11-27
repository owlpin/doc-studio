import { CheckCircle2, ExternalLink, Loader2, LogIn, LogOut, PlugZap, RefreshCw, TriangleAlert, XCircle } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { bridge, type ModelOption, type SettingsView, type SignInState, type SubscriptionView, type UsageView } from "@/lib/bridge";
import { cn } from "@/lib/utils";

type Result = { ok: boolean; message: string };

export function SettingsDialog({ open, onOpenChange }: { open: boolean; onOpenChange: (v: boolean) => void }) {
  const [view, setView] = useState<SettingsView | null>(null);

  const reload = useCallback(async () => {
    if (bridge) setView(await bridge.getSettings());
  }, []);

  useEffect(() => {
    if (open) void reload();
  }, [open, reload]);

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent className="grid-cols-1 gap-0 overflow-hidden p-0 sm:max-w-2xl">
        <DialogHeader className="border-b px-6 py-4">
          <DialogTitle>模型订阅</DialogTitle>
          <DialogDescription className="break-words">
            {view?.activeSummary ? (
              <>当前使用：{view.activeSummary}</>
            ) : (
              <span className="text-destructive">{view ? view.activeError : "加载中…"}</span>
            )}
          </DialogDescription>
        </DialogHeader>

        {!bridge ? (
          <p className="p-6 text-sm text-muted-foreground">请在 Doc Studio 桌面应用中修改设置。</p>
        ) : (
          <div className="max-h-[min(560px,75vh)] space-y-4 overflow-y-auto px-6 py-5">
            {view?.subscriptions.map((sub) => (
              <SubscriptionCard
                key={sub.id}
                sub={sub}
                active={view.active === sub.id}
                onChanged={(v) => (v ? setView(v) : void reload())}
              />
            ))}
            <p className="text-[11px] leading-snug break-all text-muted-foreground">
              登录信息仅保存在本机 {view?.settingsPath}（仅当前用户可读）。切换后下一条消息即生效，无需重启。
            </p>
          </div>
        )}
      </DialogContent>
    </Dialog>
  );
}

function SubscriptionCard({
  sub,
  active,
  onChanged,
}: {
  sub: SubscriptionView;
  active: boolean;
  onChanged: (v?: SettingsView) => void;
}) {
  const [signIn, setSignIn] = useState<SignInState>({ state: "idle" });
  const [models, setModels] = useState<ModelOption[] | null>(null);
  const [model, setModel] = useState(sub.model ?? "");
  const [busy, setBusy] = useState<"test" | "save" | "models" | null>(null);
  const [result, setResult] = useState<Result | null>(null);
  const [usage, setUsage] = useState<UsageView | null>(null);
  const [usageBusy, setUsageBusy] = useState(false);
  const poll = useRef<ReturnType<typeof setInterval> | undefined>(undefined);

  useEffect(() => () => clearInterval(poll.current), []);
  useEffect(() => setModel(sub.model ?? ""), [sub.model]);

  const loadModels = useCallback(
    async (fresh = false) => {
      if (!bridge) return;
      setBusy("models");
      try {
        setModels(await bridge.listModels(sub.id, fresh));
      } catch (e) {
        setResult({ ok: false, message: cleanIpcError(e) });
      } finally {
        setBusy(null);
      }
    },
    [sub.id],
  );

  const loadUsage = useCallback(async () => {
    if (!bridge) return;
    setUsageBusy(true);
    try {
      setUsage(await bridge.usage(sub.id));
    } finally {
      setUsageBusy(false);
    }
  }, [sub.id]);

  useEffect(() => {
    if (!sub.signedIn) {
      setModels(null);
      setUsage(null);
      return;
    }
    void loadModels();
    void loadUsage();
  }, [sub.signedIn, sub.account, loadModels, loadUsage]);

  async function startSignIn() {
    if (!bridge) return;
    setResult(null);
    setSignIn({ state: "waiting" });
    await bridge.signIn(sub.id);
    clearInterval(poll.current);
    poll.current = setInterval(async () => {
      const s = await bridge!.signInStatus(sub.id);
      setSignIn(s);
      if (s.state === "done" || s.state === "error" || s.state === "idle") {
        clearInterval(poll.current);
        if (s.state === "done") {
          setResult({ ok: true, message: "登录成功" });
          onChanged();
        }
      }
    }, 1500);
  }

  async function cancelSignIn() {
    clearInterval(poll.current);
    await bridge?.cancelSignIn(sub.id);
    setSignIn({ state: "idle" });
  }

  async function signOut() {
    if (!bridge) return;
    setResult(null);
    setSignIn({ state: "idle" });
    onChanged(await bridge.signOut(sub.id));
  }

  async function use() {
    if (!bridge) return;
    setBusy("save");
    setResult(null);
    try {
      onChanged(await bridge.setActive(sub.id, model));
      setResult({ ok: true, message: `已切换，下一条消息起使用「${sub.label}」` });
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setBusy(null);
    }
  }

  async function test() {
    if (!bridge) return;
    setBusy("test");
    setResult(null);
    try {
      setResult(await bridge.testSubscription(sub.id, model || models?.[0]?.id || ""));
    } finally {
      setBusy(null);
    }
  }

  const waiting = signIn.state === "waiting";

  return (
    <section className={cn("space-y-3 rounded-lg border p-4", active && "border-primary/50 bg-primary/[0.03]")}>
      <div className="flex items-center gap-2">
        <div className="font-medium">{sub.label}</div>
        {active && <Badge className="h-5 px-1.5 text-[10px]">使用中</Badge>}
        {sub.signedIn && <span className="min-w-0 truncate text-xs text-muted-foreground">{sub.account ?? "已登录"}</span>}
        <a
          href={sub.homepage}
          target="_blank"
          rel="noreferrer"
          className="ml-auto inline-flex items-center gap-1 text-xs text-muted-foreground hover:text-foreground"
        >
          官网 <ExternalLink className="size-3" />
        </a>
      </div>

      {!sub.signedIn ? (
        <div className="space-y-2">
          {waiting ? (
            <div className="flex flex-wrap items-center gap-2 text-sm">
              <Loader2 className="size-4 animate-spin" />
              <span>请在浏览器中完成登录…</span>
              {signIn.url && (
                <a href={signIn.url} target="_blank" rel="noreferrer" className="text-xs underline">
                  浏览器没有打开？点此
                </a>
              )}
              <Button variant="ghost" size="sm" className="ml-auto" onClick={() => void cancelSignIn()}>
                取消
              </Button>
            </div>
          ) : (
            <Button size="sm" onClick={() => void startSignIn()}>
              <LogIn /> 登录 {sub.label}
            </Button>
          )}
          {signIn.state === "error" && <Notice ok={false} message={`登录失败：${signIn.error}`} />}
        </div>
      ) : (
        <div className="space-y-3">
          <div className="flex items-center gap-2">
            <label htmlFor={`model-${sub.id}`} className="shrink-0 text-xs text-muted-foreground">
              模型
            </label>
            <select
              id={`model-${sub.id}`}
              className="h-8 min-w-0 flex-1 rounded-md border bg-background px-2 text-sm"
              value={model}
              onChange={(e) => setModel(e.target.value)}
              disabled={!models}
            >
              <option value="">{models ? `默认（${models[0]?.name ?? "无"}）` : "加载中…"}</option>
              {models?.map((m) => (
                <option key={m.id} value={m.id}>
                  {m.name}
                  {m.name !== m.id ? ` · ${m.id}` : ""}
                  {m.free ? "（免费）" : m.rate ? `（×${m.rate}）` : ""}
                </option>
              ))}
            </select>
            <Button variant="ghost" size="icon" className="size-8" title="刷新模型列表" disabled={busy !== null} onClick={() => void loadModels(true)}>
              <RefreshCw className={cn(busy === "models" && "animate-spin")} />
            </Button>
          </div>

          <UsagePanel usage={usage} busy={usageBusy} onRefresh={() => void loadUsage()} />

          <div className="flex flex-wrap justify-end gap-2">
            <Button variant="ghost" size="sm" className="mr-auto" disabled={busy !== null} onClick={() => void signOut()}>
              <LogOut /> 退出登录
            </Button>
            <Button variant="outline" size="sm" disabled={busy !== null || !models} onClick={() => void test()}>
              {busy === "test" ? <Loader2 className="animate-spin" /> : <PlugZap />} 测试连接
            </Button>
            <Button size="sm" disabled={busy !== null} onClick={() => void use()}>
              {busy === "save" && <Loader2 className="animate-spin" />} {active ? "保存模型" : "设为当前"}
            </Button>
          </div>
        </div>
      )}

      {result && <Notice {...result} />}

      <p className="flex items-start gap-1.5 text-[11px] leading-snug text-muted-foreground">
        <TriangleAlert className="mt-px size-3 shrink-0" />
        {sub.risk}
      </p>
    </section>
  );
}

function UsagePanel({ usage, busy, onRefresh }: { usage: UsageView | null; busy: boolean; onRefresh: () => void }) {
  const windows = usage?.windows?.filter((w) => typeof w.used === "number") ?? [];
  return (
    <div className="space-y-1.5 rounded-md bg-muted/40 px-3 py-2 text-xs">
      <div className="flex items-center gap-2">
        <span className="font-medium">用量</span>
        {usage?.plan && <span className="text-muted-foreground">{usage.plan}</span>}
        {usage?.until && <span className="text-muted-foreground">· 到 {new Date(usage.until).toLocaleDateString()}</span>}
        <button type="button" className="ml-auto text-muted-foreground hover:text-foreground" title="刷新用量" onClick={onRefresh}>
          <RefreshCw className={cn("size-3", busy && "animate-spin")} />
        </button>
      </div>
      {!usage ? (
        <div className="text-muted-foreground">{busy ? "读取中…" : "—"}</div>
      ) : usage.error && !windows.length && !usage.balance ? (
        <div className="break-all text-muted-foreground">{usage.error}</div>
      ) : (
        <>
          {windows.map((w) => (
            <div key={w.name} className="space-y-0.5">
              <div className="flex justify-between text-muted-foreground">
                <span>{w.name}</span>
                <span>{w.display ?? `已用 ${Math.round(w.used!)}%`}</span>
              </div>
              <div className="h-1.5 overflow-hidden rounded-full bg-muted">
                <div
                  className={cn("h-full rounded-full", w.used! >= 90 ? "bg-destructive" : "bg-primary")}
                  style={{ width: `${Math.min(100, Math.max(0, w.used!))}%` }}
                />
              </div>
            </div>
          ))}
          {usage.balance && <div className="text-muted-foreground">剩余：{usage.balance}</div>}
        </>
      )}
    </div>
  );
}

function Notice({ ok, message }: Result) {
  return (
    <div
      className={cn(
        "flex items-start gap-2 rounded-md border px-3 py-2 text-xs break-all",
        ok ? "border-emerald-500/40 text-emerald-700 dark:text-emerald-400" : "border-destructive/40 text-destructive",
      )}
    >
      {ok ? <CheckCircle2 className="mt-px size-3.5 shrink-0" /> : <XCircle className="mt-px size-3.5 shrink-0" />}
      {message}
    </div>
  );
}

/** "Error invoking remote method 'x': Error: msg" -> "msg" */
function cleanIpcError(e: unknown): string {
  return String((e as Error).message ?? e).replace(/^Error invoking remote method '[^']+': (Error: )?/, "");
}
