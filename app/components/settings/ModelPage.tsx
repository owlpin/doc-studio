import { CheckCircle2, ChevronDown, CircleAlert, Coins, ExternalLink, Loader2, LogIn, LogOut, PlugZap, RefreshCw, Sparkles, TriangleAlert } from "lucide-react";
import { useEffect, useState } from "react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { bridge, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import {
  ActiveMark,
  BrowserSignIn,
  cleanIpcError,
  CurrentBadge,
  GroupHeader,
  Notice,
  type OwlpinBalanceState,
  type Result,
  revealSourceCard,
  sourceCardClass,
  sourceCardId,
  useBrowserSignIn,
} from "./shared";
import { ApiSection } from "./ApiCard";
import { SubscriptionCard } from "./SubscriptionCard";
import { CREDITS_SHOP_URL, OWLPIN_BILLING_URL } from "../../../electron/links";

/**
 * Every model source, in the order we recommend them: official APIs with the user's own key, then Owlpin Gateway
 * (for testing only: no key needed, credits), then the third-party subscriptions (unofficial clients, account risk),
 * shown only in 开发模式.
 * The banner on top and the checked card say which one is in effect.
 */
export function ModelPage(props: { view: SettingsView; balance: OwlpinBalanceState; onChanged: (v?: SettingsView) => void }) {
  const { view, onChanged } = props;
  const devMode = useDevMode();
  return (
    <div className="space-y-8">
      <div className="space-y-4">
        <CurrentSourceBanner view={view} />
        <ApiSection view={view} onChanged={onChanged} />
      </div>
      <div className="space-y-3">
        <GroupHeader title="测试通道" description="不想申请 API Key 时，可以先用 Owlpin Gateway 体验。仅供测试，长期使用请接入官方 API。" />
        <OwlpinCard {...props} />
      </div>
      {devMode && (
        <div className="space-y-3">
          <div className="text-xs text-muted-foreground">开发模式</div>
          {view.subscriptions.length > 0 && <SubscriptionGroup view={view} onChanged={onChanged} />}
        </div>
      )}
    </div>
  );
}

/**
 * 开发模式: turned on and off with a hidden shortcut, ⌥⇧⌘U (Ctrl+Alt+Shift+U); remembered across restarts.
 * It shows the 第三方订阅 (WorkBuddy / 千问办公), hidden otherwise.
 */
const DEV_MODE_KEY = "doc-studio.devMode";
function useDevMode(): boolean {
  const [show, setShow] = useState(() => {
    try {
      return localStorage.getItem(DEV_MODE_KEY) === "1";
    } catch {
      return false;
    }
  });
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      // e.code: with ⌥ held, e.key is a special character on macOS.
      if (e.code !== "KeyU" || !e.altKey || !e.shiftKey || !(e.metaKey || e.ctrlKey)) return;
      e.preventDefault();
      setShow((prev) => {
        const next = !prev;
        try {
          if (next) localStorage.setItem(DEV_MODE_KEY, "1");
          else localStorage.removeItem(DEV_MODE_KEY);
        } catch {
          // Storage unavailable: the toggle lasts until the settings close.
        }
        return next;
      });
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, []);
  return show;
}

function sourceKind(view: SettingsView): string | null {
  const a = view.active;
  if (!a) return null;
  if (a === "owlpin") return "Owlpin Gateway";
  if (a.startsWith("api:")) return "官方 API";
  if (view.subscriptions.some((s) => s.id === a)) return "第三方订阅";
  return null;
}

/** Which source the next message goes to, or why there is none; "查看" scrolls to its card. */
function CurrentSourceBanner({ view }: { view: SettingsView }) {
  if (!view.activeSummary) {
    return (
      <div className="flex items-start gap-3 rounded-lg border border-destructive/40 bg-destructive/[0.05] px-4 py-3">
        <CircleAlert className="mt-0.5 size-5 shrink-0 text-destructive" />
        <div className="min-w-0 space-y-0.5">
          <div className="text-sm font-medium text-destructive">{view.activeError || "还没有可用的模型"}</div>
          <div className="text-xs text-muted-foreground">请在下方登录或添加一个模型来源，并设为当前。</div>
        </div>
      </div>
    );
  }
  const kind = sourceKind(view);
  const active = view.active;
  return (
    <div className="flex items-center gap-3 rounded-lg border border-emerald-500/40 bg-emerald-500/[0.07] px-4 py-3">
      <CheckCircle2 className="size-5 shrink-0 text-emerald-600 dark:text-emerald-400" />
      <div className="min-w-0 flex-1">
        <div className="flex items-center gap-1.5 text-xs text-emerald-700 dark:text-emerald-400">
          当前使用
          {kind && <span className="rounded bg-background/80 px-1.5 py-px text-[10px] ring-1 ring-border">{kind}</span>}
        </div>
        <div className="truncate text-sm font-semibold" title={view.activeSummary}>
          {view.activeSummary}
        </div>
      </div>
      {active && (
        <Button variant="ghost" size="sm" className="shrink-0 text-muted-foreground" onClick={() => revealSourceCard(active)}>
          查看
        </Button>
      )}
    </div>
  );
}

/** WorkBuddy / 千问办公: unofficial clients, so last and quiet, folded until one is used; the risk shows when opened. */
function SubscriptionGroup({ view, onChanged }: { view: SettingsView; onChanged: (v?: SettingsView) => void }) {
  const inUse = view.subscriptions.some((s) => s.signedIn || view.active === s.id);
  const [open, setOpen] = useState(inUse);
  useEffect(() => {
    if (inUse) setOpen(true);
  }, [inUse]);
  const names = view.subscriptions.map((s) => s.label).join(" / ");
  return (
    <div className="space-y-3">
      <button
        type="button"
        className={cn(
          "flex w-full items-center gap-3 rounded-lg px-4 py-3 text-left transition-colors hover:bg-muted/50",
          open ? "bg-muted/30" : "border border-dashed",
        )}
        aria-expanded={open}
        onClick={() => setOpen((o) => !o)}
      >
        <div className="min-w-0 flex-1">
          <div className="text-[13px] font-semibold">第三方订阅</div>
          <div className="mt-0.5 flex items-center gap-1.5 text-xs text-muted-foreground">
            <span className="truncate">{names}</span>
            {!open && (
              <span className="inline-flex shrink-0 items-center gap-0.5 text-amber-600 dark:text-amber-400">
                <TriangleAlert className="size-3" /> 有风险
              </span>
            )}
          </div>
        </div>
        <ChevronDown className={cn("size-4 shrink-0 text-muted-foreground transition-transform", open && "rotate-180")} />
      </button>
      {open && (
        <>
          <p className="flex items-start gap-1.5 rounded-md bg-amber-500/10 px-3 py-2 text-xs text-amber-700 dark:text-amber-400">
            <TriangleAlert className="mt-px size-3.5 shrink-0" />
            通过非官方客户端使用 {names} 订阅，可能违反其服务条款，账号存在被限制的风险。
          </p>
          {view.subscriptions.map((sub) => (
            <SubscriptionCard key={sub.id} sub={sub} active={view.active === sub.id} onChanged={onChanged} />
          ))}
        </>
      )}
    </div>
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

  const current = active && !o.expired;
  const use = () =>
    run("use", async () => {
      onChanged(await bridge!.setActive("owlpin", ""));
      return { ok: true, message: "已切换到 Owlpin Gateway，下一条消息起生效" };
    });

  return (
    <section id={sourceCardId("owlpin")} className={sourceCardClass(current)}>
      <div className="flex items-center gap-3">
        <div className="flex size-9 shrink-0 items-center justify-center rounded-lg bg-primary/10 text-primary">
          <Sparkles className="size-4.5" />
        </div>
        <div className="min-w-0 flex-1">
          <div className="flex items-center gap-2">
            <ActiveMark active={current} onSelect={signedOut ? undefined : () => void use()} disabled={busy !== null} />
            <span className="font-medium">Owlpin Gateway</span>
            <Badge variant="secondary" className="h-5 bg-amber-500/10 px-1.5 text-[10px] font-normal text-amber-700 dark:text-amber-400">
              仅供测试
            </Badge>
            {o.signedIn && <span className="min-w-0 truncate text-xs text-muted-foreground">{o.email}</span>}
          </div>
          <p className="mt-0.5 text-xs text-muted-foreground">
            {o.expired ? "登录已过期，请重新登录。" : "登录即用，无需 API Key，按积分计费。可用性和额度不作保证，可能随时调整或停止。"}
          </p>
        </div>
        {current && <CurrentBadge />}
        {signedOut && flow.signIn.state !== "waiting" && (
          <div className="flex shrink-0 items-center gap-1">
            {o.expired && (
              <Button variant="ghost" size="sm" disabled={busy !== null} onClick={() => void logout()}>
                退出登录
              </Button>
            )}
            <Button size="sm" onClick={() => void flow.start()}>
              <LogIn /> {o.expired ? "重新登录" : "登录 / 注册"}
            </Button>
          </div>
        )}
      </div>

      {signedOut ? (
        flow.signIn.state === "waiting" ? (
          <BrowserSignIn flow={flow} label="登录" />
        ) : (
          flow.signIn.state === "error" && <Notice ok={false} message={`登录失败：${flow.signIn.error}`} />
        )
      ) : (
        <div className="space-y-3">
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
              <Button size="sm" disabled={busy !== null} onClick={() => void use()}>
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
