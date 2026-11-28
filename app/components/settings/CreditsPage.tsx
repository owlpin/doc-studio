import { Coins, ExternalLink, Loader2, RefreshCw } from "lucide-react";
import { useCallback, useEffect, useState } from "react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { bridge, type CreditEntry } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { CREDIT_SHOP_URL } from "../../../electron/links";
import { cleanIpcError, formatCredits, Notice, type OwlpinCredits, type Result, type SettingsTab } from "./shared";

/** Doc Studio credits (1 credit = 1 Cloudflare Workers AI neuron): balance, redeeming a code, the last three months. */
export function CreditsPage({ credits, onGoto }: { credits: OwlpinCredits; onGoto: (tab: SettingsTab) => void }) {
  const { balance, busy, error } = credits;
  const [code, setCode] = useState("");
  const [redeeming, setRedeeming] = useState(false);
  const [result, setResult] = useState<Result | null>(null);

  if (!credits.signedIn) {
    return (
      <div className="flex flex-col items-center gap-3 rounded-lg border border-dashed px-6 py-10 text-center">
        <Coins className="size-6 text-muted-foreground" />
        <p className="text-sm text-muted-foreground">登录云鸮小助账号后可查看和兑换积分</p>
        <Button size="sm" onClick={() => onGoto("model")}>
          去登录
        </Button>
      </div>
    );
  }

  async function redeem() {
    if (!bridge || !code.trim()) return;
    setRedeeming(true);
    setResult(null);
    try {
      const r = await bridge.owlpin.redeem(code);
      setCode("");
      if (r.kind === "neurons") {
        credits.setBalance({ neurons: r.balance });
        setResult({ ok: true, message: `已到账 ${formatCredits(r.added)} 积分，当前 ${formatCredits(r.balance)} 积分` });
      } else {
        setResult({ ok: true, message: `这是 Ast 点数兑换码，已兑换到 Ast 账户（${r.added} 点，当前 ${r.balance} 点），不是 Doc Studio 积分` });
      }
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setRedeeming(false);
    }
  }

  return (
    <>
      <section className="space-y-3 rounded-lg border p-4">
        <div className="flex items-start gap-2">
          <div className="space-y-0.5">
            <div className="text-xs text-muted-foreground">当前积分</div>
            <div className={cn("text-2xl font-semibold tabular-nums", balance && balance.neurons <= 0 && "text-destructive")}>
              {balance ? formatCredits(balance.neurons) : busy ? "读取中…" : "—"}
            </div>
          </div>
          <Button variant="ghost" size="icon" className="ml-auto size-8" title="刷新积分" onClick={() => void credits.load()}>
            <RefreshCw className={cn(busy && "animate-spin")} />
          </Button>
        </div>
        {error && <div className="text-xs break-all text-muted-foreground">{error}</div>}
        <form
          className="flex items-center gap-2"
          onSubmit={(e) => {
            e.preventDefault();
            void redeem();
          }}
        >
          <Input
            value={code}
            onChange={(e) => setCode(e.target.value)}
            placeholder="输入兑换码，如 OWL-XXXX-XXXX-XXXX"
            className="h-8 min-w-0 flex-1 text-sm"
            aria-label="兑换码"
            spellCheck={false}
            autoComplete="off"
          />
          <Button type="submit" variant="outline" size="sm" disabled={redeeming || !code.trim()}>
            {redeeming && <Loader2 className="animate-spin" />} 兑换
          </Button>
        </form>
        {result && <Notice {...result} />}
        <div className="flex items-center gap-2 text-xs text-muted-foreground">
          <span className="min-w-0 flex-1">没有兑换码？在店铺购买，付款后自动发码，复制回这里兑换。</span>
          <Button asChild variant="ghost" size="sm" className="-my-1 h-7 shrink-0">
            <a href={CREDIT_SHOP_URL} target="_blank" rel="noreferrer">
              <ExternalLink /> 购买积分
            </a>
          </Button>
        </div>
      </section>

      {/* the balance changes after a redeem or a refresh: reload the history with it */}
      <CreditHistoryList refreshKey={balance?.neurons} />
    </>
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
    <section className="space-y-1 text-xs">
      <div className="font-medium text-muted-foreground">最近三个月明细</div>
      {error && <div className="break-all text-destructive">{error}</div>}
      {entries === null ? (
        !error && <div className="py-2 text-muted-foreground">读取中…</div>
      ) : entries.length === 0 ? (
        <div className="py-2 text-muted-foreground">最近三个月没有积分记录</div>
      ) : (
        <ul className="divide-y rounded-lg border px-3">
          {entries.map((e) => (
            <li key={e.id} className="flex items-start gap-2 py-2">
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
              <span className={cn("shrink-0 tabular-nums", e.delta < 0 ? "text-destructive" : "text-emerald-700 dark:text-emerald-400")}>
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
          className="w-full py-1.5 text-muted-foreground hover:text-foreground disabled:opacity-50"
          disabled={loading}
          onClick={() => void load(page + 1)}
        >
          {loading ? "读取中…" : "加载更多"}
        </button>
      )}
    </section>
  );
}
