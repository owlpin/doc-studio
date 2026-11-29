import { Coins, ExternalLink, Loader2, LogOut, PlugZap, RefreshCw } from "lucide-react";
import { useEffect, useState } from "react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { bridge, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { BrowserSignIn, cleanIpcError, Notice, type OwlpinBalanceState, type Result, useBrowserSignIn } from "./shared";
import { SubscriptionCard } from "./SubscriptionCard";
import { CREDITS_SHOP_URL, OWLPIN_BILLING_URL } from "../../../electron/links";

/** Every model source in one list: 云鸮小助 first, then the third-party subscriptions. */
export function ModelPage(props: { view: SettingsView; balance: OwlpinBalanceState; onChanged: (v?: SettingsView) => void }) {
  const { view, onChanged } = props;
  return (
    <>
      <OwlpinCard {...props} />
      {view.subscriptions.map((sub) => (
        <SubscriptionCard key={sub.id} sub={sub} active={view.active === sub.id} onChanged={onChanged} />
      ))}
    </>
  );
}

/**
 * The Owlpin account (Owlpin Gateway): signed in (and signed up) in the browser. Signed in: the "Auto" model
 * (the gateway picks it), paid with credits; the balance line links to the console to top up.
 */
function OwlpinCard({
  view,
  balance: balanceState,
  onChanged,
}: {
  view: SettingsView;
  balance: OwlpinBalanceState;
  onChanged: (v?: SettingsView) => void;
}) {
  const o = view.owlpin;
  const active = view.active === "owlpin";
  const [busy, setBusy] = useState<"test" | "use" | "logout" | null>(null);
  const [result, setResult] = useState<Result | null>(null);
  // Another source took over: the "已切换…" notice no longer holds.
  useEffect(() => {
    if (!active) setResult(null);
  }, [active]);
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
  const { balance } = balanceState;
  const empty = balance !== null && balance.balance <= 0;

  return (
    <section className={cn("space-y-3 rounded-lg border p-4", active && !o.expired && "border-primary/50 bg-primary/[0.03]")}>
      <div className="flex items-center gap-2">
        <div className="font-medium">云鸮小助</div>
        {active && !o.expired && <Badge className="h-5 px-1.5 text-[10px]">使用中</Badge>}
        {o.signedIn && <span className="min-w-0 truncate text-xs text-muted-foreground">{o.email}</span>}
      </div>

      {signedOut ? (
        <div className="space-y-2">
          <p className="text-xs text-muted-foreground">
            {o.expired ? "登录已过期，请重新登录。" : "在浏览器中登录或注册云鸮小助账号，按积分计费。"}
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
          <div className="flex items-center gap-2 text-xs">
            <span className="shrink-0 text-muted-foreground">模型</span>
            <span className="font-medium">{o.model}</span>
          </div>

          <div className="flex w-full items-center gap-2 rounded-md bg-muted/40 px-3 py-2 text-xs">
            <Coins className="size-3.5 text-muted-foreground" />
            <span className="font-medium">积分</span>
            <span className={cn("min-w-0 truncate", empty && "text-destructive")}>
              {balance ? balance.credits : balanceState.busy ? "读取中…" : balanceState.error ? "读取失败" : "—"}
            </span>
            <button
              type="button"
              className="text-muted-foreground hover:text-foreground disabled:opacity-50"
              title="刷新余额"
              disabled={balanceState.busy}
              onClick={() => void balanceState.load()}
            >
              <RefreshCw className={cn("size-3.5", balanceState.busy && "animate-spin")} />
            </button>
            <a
              href={OWLPIN_BILLING_URL}
              target="_blank"
              rel="noreferrer"
              className="ml-auto inline-flex shrink-0 items-center gap-0.5 text-muted-foreground hover:text-foreground"
            >
              充值 / 用量 <ExternalLink className="size-3" />
            </a>
          </div>
          {balanceState.error && <p className="text-xs text-destructive">{balanceState.error}</p>}
          {empty && (
            <p className="flex items-center gap-1 text-xs text-destructive">
              积分已用完，充值后才能对话。
              <a href={CREDITS_SHOP_URL} target="_blank" rel="noreferrer" className="inline-flex items-center gap-0.5 underline">
                购买兑换码 <ExternalLink className="size-3" />
              </a>
            </p>
          )}

          <div className="flex flex-wrap justify-end gap-2">
            <Button variant="ghost" size="sm" className="mr-auto" disabled={busy !== null} onClick={() => void logout()}>
              <LogOut /> 退出登录
            </Button>
            <Button variant="outline" size="sm" disabled={busy !== null} onClick={() => void run("test", () => bridge!.testSubscription("owlpin", ""))}>
              {busy === "test" ? <Loader2 className="animate-spin" /> : <PlugZap />} 测试连接
            </Button>
            {!active && (
              <Button
                size="sm"
                disabled={busy !== null}
                onClick={() =>
                  void run("use", async () => {
                    onChanged(await bridge!.setActive("owlpin", ""));
                    return { ok: true, message: "已切换到云鸮小助，下一条消息起生效" };
                  })
                }
              >
                {busy === "use" && <Loader2 className="animate-spin" />} 设为当前
              </Button>
            )}
          </div>
        </div>
      )}

      {result && <Notice {...result} />}
    </section>
  );
}
