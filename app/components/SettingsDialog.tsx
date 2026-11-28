import { CheckCircle2, ChevronDown, Coins, ExternalLink, Loader2, LogIn, LogOut, PlugZap, RefreshCw, TriangleAlert, XCircle } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Dialog, DialogContent, DialogDescription, DialogHeader, DialogTitle } from "@/components/ui/dialog";
import { Input } from "@/components/ui/input";
import { bridge, type CreditEntry, type ModelOption, type OwlpinBalance, type SettingsView, type SignInState, type SubscriptionView, type UsageView } from "@/lib/bridge";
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
          <DialogTitle>模型</DialogTitle>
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
            {view && <OwlpinCard view={view} onChanged={(v) => (v ? setView(v) : void reload())} />}
            {view && <p className="pt-1 text-xs font-medium text-muted-foreground">或使用已有订阅</p>}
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

/** Browser sign-in for a subscription or the Owlpin account ("owlpin"): start it, poll its state, cancel it. */
function useBrowserSignIn(id: string, onDone: () => void) {
  const [signIn, setSignIn] = useState<SignInState>({ state: "idle" });
  const poll = useRef<ReturnType<typeof setInterval> | undefined>(undefined);
  const onDoneRef = useRef(onDone);
  onDoneRef.current = onDone;
  useEffect(() => () => clearInterval(poll.current), []);

  async function start() {
    if (!bridge) return;
    setSignIn({ state: "waiting" });
    await bridge.signIn(id);
    clearInterval(poll.current);
    poll.current = setInterval(async () => {
      const s = await bridge!.signInStatus(id);
      setSignIn(s);
      if (s.state === "done" || s.state === "error" || s.state === "idle") {
        clearInterval(poll.current);
        if (s.state === "done") onDoneRef.current();
      }
    }, 1500);
  }

  async function cancel() {
    clearInterval(poll.current);
    await bridge?.cancelSignIn(id);
    setSignIn({ state: "idle" });
  }

  return { signIn, start, cancel, reset: () => setSignIn({ state: "idle" }) };
}

/** "Waiting for the browser" line, or the button that starts the sign-in, plus its error. */
function BrowserSignIn({ flow, label }: { flow: ReturnType<typeof useBrowserSignIn>; label: string }) {
  const { signIn } = flow;
  return (
    <div className="space-y-2">
      {signIn.state === "waiting" ? (
        <div className="flex flex-wrap items-center gap-2 text-sm">
          <Loader2 className="size-4 animate-spin" />
          <span>请在浏览器中完成登录…</span>
          {signIn.url && (
            <a href={signIn.url} target="_blank" rel="noreferrer" className="text-xs underline">
              浏览器没有打开？点此
            </a>
          )}
          <Button variant="ghost" size="sm" className="ml-auto" onClick={() => void flow.cancel()}>
            取消
          </Button>
        </div>
      ) : (
        <Button size="sm" onClick={() => void flow.start()}>
          <LogIn /> {label}
        </Button>
      )}
      {signIn.state === "error" && <Notice ok={false} message={`登录失败：${signIn.error}`} />}
    </div>
  );
}

/** Formats Doc Studio credits (neurons are whole numbers; a paid chat can leave the balance slightly negative). */
const formatCredits = (n: number) => Math.round(n).toLocaleString("zh-CN");

/**
 * The Owlpin account: signed in (and signed up) in the browser. Signed in: the free model or a paid one
 * (billed in Doc Studio credits), the credit balance, and redeeming credit codes.
 */
function OwlpinCard({ view, onChanged }: { view: SettingsView; onChanged: (v?: SettingsView) => void }) {
  const o = view.owlpin;
  const active = view.active === "owlpin";
  const [busy, setBusy] = useState<"test" | "use" | "logout" | "models" | "redeem" | null>(null);
  const [models, setModels] = useState<ModelOption[] | null>(null);
  // "" = the free model
  const [model, setModel] = useState(o.modelId ?? "");
  const [balance, setBalance] = useState<OwlpinBalance | null>(null);
  const [balanceBusy, setBalanceBusy] = useState(false);
  const [balanceError, setBalanceError] = useState<string | null>(null);
  const [code, setCode] = useState("");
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

  const loadBalance = useCallback(async () => {
    if (!bridge) return;
    setBalanceBusy(true);
    setBalanceError(null);
    try {
      setBalance(await bridge.owlpin.balance());
    } catch (e) {
      setBalanceError(cleanIpcError(e));
    } finally {
      setBalanceBusy(false);
    }
  }, []);

  useEffect(() => {
    if (signedOut) {
      setModels(null);
      setBalance(null);
      return;
    }
    void loadModels();
    void loadBalance();
  }, [signedOut, o.email, loadModels, loadBalance]);

  const chosen = models?.find((m) => m.id === model);
  const chosenName = chosen?.name ?? (model ? model : o.model);
  const chosenPaid = Boolean(model);

  const redeem = () =>
    run("redeem", async () => {
      const r = await bridge!.owlpin.redeem(code);
      setCode("");
      if (r.kind === "neurons") {
        setBalance({ neurons: r.balance });
        return { ok: true, message: `已到账 ${formatCredits(r.added)} 积分，当前 ${formatCredits(r.balance)} 积分` };
      }
      return { ok: true, message: `这是 Ast 点数兑换码，已兑换到 Ast 账户（${r.added} 点，当前 ${r.balance} 点），不是 Doc Studio 积分` };
    });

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

          <CreditsPanel
            balance={balance}
            busy={balanceBusy}
            error={balanceError}
            onRefresh={() => void loadBalance()}
            code={code}
            onCodeChange={setCode}
            redeeming={busy === "redeem"}
            onRedeem={() => void redeem()}
            disabled={busy !== null}
          />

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

function SubscriptionCard({
  sub,
  active,
  onChanged,
}: {
  sub: SubscriptionView;
  active: boolean;
  onChanged: (v?: SettingsView) => void;
}) {
  const [models, setModels] = useState<ModelOption[] | null>(null);
  const [model, setModel] = useState(sub.model ?? "");
  const [busy, setBusy] = useState<"test" | "save" | "models" | null>(null);
  const [result, setResult] = useState<Result | null>(null);
  const [usage, setUsage] = useState<UsageView | null>(null);
  const [usageBusy, setUsageBusy] = useState(false);
  const flow = useBrowserSignIn(sub.id, () => {
    setResult({ ok: true, message: "登录成功" });
    onChanged();
  });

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

  async function signOut() {
    if (!bridge) return;
    setResult(null);
    flow.reset();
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
        <BrowserSignIn flow={flow} label={`登录 ${sub.label}`} />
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

/** Doc Studio credits (1 credit = 1 Cloudflare Workers AI neuron) and redeeming a credit code. */
function CreditsPanel(props: {
  balance: OwlpinBalance | null;
  busy: boolean;
  error: string | null;
  onRefresh: () => void;
  code: string;
  onCodeChange: (v: string) => void;
  redeeming: boolean;
  onRedeem: () => void;
  disabled: boolean;
}) {
  const { balance, busy, error } = props;
  const [showHistory, setShowHistory] = useState(false);
  return (
    <div className="space-y-2 rounded-md bg-muted/40 px-3 py-2 text-xs">
      <div className="flex items-center gap-2">
        <Coins className="size-3.5 text-muted-foreground" />
        <span className="font-medium">Doc Studio 积分</span>
        <span className={cn("tabular-nums", balance && balance.neurons <= 0 && "text-destructive")}>
          {balance ? formatCredits(balance.neurons) : busy ? "读取中…" : "—"}
        </span>
        <button
          type="button"
          className="ml-auto inline-flex items-center gap-0.5 text-muted-foreground hover:text-foreground"
          aria-expanded={showHistory}
          onClick={() => setShowHistory((v) => !v)}
        >
          明细
          <ChevronDown className={cn("size-3 transition-transform", showHistory && "rotate-180")} />
        </button>
        <button type="button" className="text-muted-foreground hover:text-foreground" title="刷新积分" onClick={props.onRefresh}>
          <RefreshCw className={cn("size-3", busy && "animate-spin")} />
        </button>
      </div>
      {error && <div className="break-all text-muted-foreground">{error}</div>}
      {/* the balance changes after a redeem or a refresh: reload the history with it */}
      {showHistory && <CreditHistoryList refreshKey={balance?.neurons} />}
      <form
        className="flex items-center gap-2"
        onSubmit={(e) => {
          e.preventDefault();
          if (props.code.trim()) props.onRedeem();
        }}
      >
        <Input
          value={props.code}
          onChange={(e) => props.onCodeChange(e.target.value)}
          placeholder="输入兑换码，如 OWL-XXXX-XXXX-XXXX"
          className="h-8 min-w-0 flex-1 text-sm"
          aria-label="兑换码"
          spellCheck={false}
          autoComplete="off"
        />
        <Button type="submit" variant="outline" size="sm" disabled={props.disabled || !props.code.trim()}>
          {props.redeeming && <Loader2 className="animate-spin" />} 兑换
        </Button>
      </form>
    </div>
  );
}

const REASON_LABEL: Record<CreditEntry["reason"], string> = { chat: "对话", redeem: "兑换", admin_adjust: "调整" };

/** `MM-DD HH:mm`, with the year when it isn't this year. */
function formatEntryTime(iso: string): string {
  const d = new Date(iso);
  if (Number.isNaN(d.getTime())) return iso;
  const pad = (n: number) => String(n).padStart(2, "0");
  const day = `${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  return d.getFullYear() === new Date().getFullYear() ? day : `${d.getFullYear()}-${day}`;
}

/** The last three months of credit changes: paid chats (with model and tokens), redeemed codes, adjustments. */
function CreditHistoryList({ refreshKey }: { refreshKey: unknown }) {
  const [entries, setEntries] = useState<CreditEntry[] | null>(null);
  const [page, setPage] = useState(1);
  const [hasNext, setHasNext] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const load = useCallback(async (p: number) => {
    if (!bridge) return;
    setLoading(true);
    setError(null);
    try {
      const h = await bridge.owlpin.history(p);
      setEntries((prev) => (p === 1 || !prev ? h.entries : [...prev, ...h.entries]));
      setPage(h.page);
      setHasNext(h.hasNextPage);
    } catch (e) {
      setError(cleanIpcError(e));
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void load(1);
  }, [load, refreshKey]);

  return (
    <div className="space-y-1 border-t pt-2">
      <div className="text-muted-foreground">最近三个月</div>
      {error && <div className="break-all text-destructive">{error}</div>}
      {entries === null ? (
        !error && <div className="text-muted-foreground">读取中…</div>
      ) : entries.length === 0 ? (
        <div className="text-muted-foreground">最近三个月没有积分记录</div>
      ) : (
        <ul className="max-h-64 divide-y overflow-y-auto">
          {entries.map((e) => (
            <li key={e.id} className="flex items-start gap-2 py-1.5">
              <span className="w-[6.5rem] shrink-0 tabular-nums text-muted-foreground">{formatEntryTime(e.at)}</span>
              <div className="min-w-0 flex-1">
                <div className="truncate">
                  {REASON_LABEL[e.reason]}
                  {e.model && <span className="text-muted-foreground"> · {e.model}</span>}
                </div>
                {e.reason === "chat" && (e.inputTokens !== undefined || e.outputTokens !== undefined) && (
                  <div className="text-[11px] text-muted-foreground">
                    输入 {formatCredits(e.inputTokens ?? 0)} · 输出 {formatCredits(e.outputTokens ?? 0)} tokens
                    {e.partial && " · 中途断开，按已用量计"}
                  </div>
                )}
              </div>
              <span
                className={cn(
                  "shrink-0 tabular-nums",
                  e.delta < 0 ? "text-destructive" : "text-emerald-700 dark:text-emerald-400",
                )}
              >
                {e.delta > 0 ? "+" : ""}
                {formatCredits(e.delta)}
              </span>
            </li>
          ))}
        </ul>
      )}
      {hasNext && (
        <button
          type="button"
          className="w-full py-1 text-muted-foreground hover:text-foreground disabled:opacity-50"
          disabled={loading}
          onClick={() => void load(page + 1)}
        >
          {loading ? "读取中…" : "加载更多"}
        </button>
      )}
    </div>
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
