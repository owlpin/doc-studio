import { ChevronRight, Coins, Loader2, LogOut, PlugZap, RefreshCw } from "lucide-react";
import { useCallback, useEffect, useState } from "react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { bridge, type ModelOption, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { BrowserSignIn, cleanIpcError, formatCredits, Notice, type OwlpinCredits, type Result, type SettingsTab, useBrowserSignIn } from "./shared";

export function ModelPage(props: {
  view: SettingsView;
  credits: OwlpinCredits;
  onChanged: (v?: SettingsView) => void;
  onGoto: (tab: SettingsTab) => void;
}) {
  const { view, onGoto } = props;
  const signedInSubs = view.subscriptions.filter((s) => s.signedIn);
  return (
    <>
      <OwlpinCard {...props} />

      <section className="space-y-2">
        <div className="text-xs font-medium text-muted-foreground">或使用已有订阅</div>
        {signedInSubs.length === 0 ? (
          <button
            type="button"
            className="flex w-full items-center gap-2 rounded-lg border border-dashed px-4 py-3 text-left text-sm text-muted-foreground hover:bg-muted/40 hover:text-foreground"
            onClick={() => onGoto("subscriptions")}
          >
            登录 {view.subscriptions.map((s) => s.label).join(" / ")} 订阅后，也可以用它们写文档
            <ChevronRight className="ml-auto size-4 shrink-0" />
          </button>
        ) : (
          <div className="divide-y rounded-lg border">
            {signedInSubs.map((sub) => (
              <button
                key={sub.id}
                type="button"
                className="flex w-full items-center gap-2 px-4 py-2.5 text-left text-sm hover:bg-muted/40"
                onClick={() => onGoto("subscriptions")}
              >
                <span className="font-medium">{sub.label}</span>
                {view.active === sub.id && <Badge className="h-5 px-1.5 text-[10px]">使用中</Badge>}
                <span className="min-w-0 truncate text-xs text-muted-foreground">{sub.account ?? "已登录"}</span>
                <span className="ml-auto flex shrink-0 items-center text-xs text-muted-foreground">
                  设置
                  <ChevronRight className="size-4" />
                </span>
              </button>
            ))}
          </div>
        )}
      </section>
    </>
  );
}

/**
 * The Owlpin account: signed in (and signed up) in the browser. Signed in: the free model or a paid one
 * (billed in Doc Studio credits); the balance links to the credits page.
 */
function OwlpinCard({
  view,
  credits,
  onChanged,
  onGoto,
}: {
  view: SettingsView;
  credits: OwlpinCredits;
  onChanged: (v?: SettingsView) => void;
  onGoto: (tab: SettingsTab) => void;
}) {
  const o = view.owlpin;
  const active = view.active === "owlpin";
  const [busy, setBusy] = useState<"test" | "use" | "logout" | "models" | null>(null);
  const [models, setModels] = useState<ModelOption[] | null>(null);
  // "" = the free model
  const [model, setModel] = useState(o.modelId ?? "");
  const [result, setResult] = useState<Result | null>(null);
  const flow = useBrowserSignIn("owlpin", () => {
    setResult({ ok: true, message: "登录成功" });
    onChanged();
  });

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

  const logout = () =>
    run("logout", async () => {
      flow.reset();
      onChanged(await bridge!.owlpin.logout());
    });
  const signedOut = !o.signedIn || o.expired;

  useEffect(() => setModel(o.modelId ?? ""), [o.modelId]);

  const loadModels = useCallback(async () => {
    if (!bridge) return;
    setBusy("models");
    try {
      setModels(await bridge.owlpin.models());
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setBusy(null);
    }
  }, []);

  useEffect(() => {
    if (signedOut) {
      setModels(null);
      return;
    }
    void loadModels();
  }, [signedOut, o.email, loadModels]);

  const chosen = models?.find((m) => m.id === model);
  const chosenName = chosen?.name ?? (model ? model : o.model);
  const chosenPaid = Boolean(model);
  const { balance } = credits;

  return (
    <section className={cn("space-y-3 rounded-lg border p-4", active && !o.expired && "border-primary/50 bg-primary/[0.03]")}>
      <div className="flex items-center gap-2">
        <div className="font-medium">Owlpin 账号</div>
        {active && !o.expired && <Badge className="h-5 px-1.5 text-[10px]">使用中</Badge>}
        {o.signedIn && <span className="min-w-0 truncate text-xs text-muted-foreground">{o.name || o.email}</span>}
        {o.signedIn && !o.expired && (
          <Badge variant="secondary" className="ml-auto h-5 px-1.5 text-[10px]">
            {o.paid ? "积分" : "免费"}
          </Badge>
        )}
      </div>

      {signedOut ? (
        <div className="space-y-2">
          <p className="text-xs text-muted-foreground">
            {o.expired ? "登录已过期，请重新登录。" : "在浏览器中登录或注册 Owlpin 账号。"}
          </p>
          <div className="flex items-start gap-2">
            <div className="min-w-0 flex-1">
              <BrowserSignIn flow={flow} label={o.expired ? "重新登录" : "在浏览器中登录"} />
            </div>
            {o.expired && flow.signIn.state !== "waiting" && (
              <Button variant="ghost" size="sm" disabled={busy !== null} onClick={() => void logout()}>
                退出登录
              </Button>
            )}
          </div>
        </div>
      ) : (
        <div className="space-y-3">
          <div className="space-y-1">
            <div className="flex items-center gap-2">
              <label htmlFor="model-owlpin" className="shrink-0 text-xs text-muted-foreground">
                模型
              </label>
              <select
                id="model-owlpin"
                className="h-8 min-w-0 flex-1 rounded-md border bg-background px-2 text-sm"
                value={model}
                onChange={(e) => setModel(e.target.value)}
                disabled={!models}
              >
                {!models && <option value={model}>{model ? chosenName : "加载中…"}</option>}
                {models?.map((m) => (
                  <option key={m.id} value={m.free ? "" : m.id}>
                    {m.name}
                    {m.free ? "（免费）" : "（消耗积分）"}
                  </option>
                ))}
                {models && model && !chosen && <option value={model}>{model}（已下线）</option>}
              </select>
              <Button variant="ghost" size="icon" className="size-8" title="刷新模型列表" disabled={busy !== null} onClick={() => void loadModels()}>
                <RefreshCw className={cn(busy === "models" && "animate-spin")} />
              </Button>
            </div>
            <p className="text-[11px] text-muted-foreground">
              {chosenPaid ? "付费模型按用量扣 Doc Studio 积分。" : "免费模型，高峰时可能需要排队。"}
            </p>
          </div>

          <button
            type="button"
            className="flex w-full items-center gap-2 rounded-md bg-muted/40 px-3 py-2 text-left text-xs hover:bg-muted/70"
            onClick={() => onGoto("credits")}
          >
            <Coins className="size-3.5 text-muted-foreground" />
            <span className="font-medium">Doc Studio 积分</span>
            <span className={cn("tabular-nums", balance && balance.neurons <= 0 && "text-destructive")}>
              {balance ? formatCredits(balance.neurons) : credits.busy ? "读取中…" : "—"}
            </span>
            <span className="ml-auto flex items-center text-muted-foreground">
              兑换与明细
              <ChevronRight className="size-3.5" />
            </span>
          </button>

          <div className="flex flex-wrap justify-end gap-2">
            <Button variant="ghost" size="sm" className="mr-auto" disabled={busy !== null} onClick={() => void logout()}>
              <LogOut /> 退出登录
            </Button>
            <Button variant="outline" size="sm" disabled={busy !== null || !models} onClick={() => void run("test", () => bridge!.testSubscription("owlpin", model))}>
              {busy === "test" ? <Loader2 className="animate-spin" /> : <PlugZap />} 测试连接
            </Button>
            {(!active || model !== (o.modelId ?? "")) && (
              <Button
                size="sm"
                disabled={busy !== null}
                onClick={() =>
                  void run("use", async () => {
                    onChanged(await bridge!.setActive("owlpin", model));
                    return { ok: true, message: `已切换，下一条消息起使用 ${chosenName}` };
                  })
                }
              >
                {busy === "use" && <Loader2 className="animate-spin" />} {active ? "保存模型" : "设为当前"}
              </Button>
            )}
          </div>
        </div>
      )}

      {result && <Notice {...result} />}
    </section>
  );
}
