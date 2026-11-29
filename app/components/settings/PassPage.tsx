import { ExternalLink, Loader2, RefreshCw, Ticket } from "lucide-react";
import { useState } from "react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { bridge } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { PASS_SHOP_URL } from "../../../electron/links";
import { cleanIpcError, formatPassTime, Notice, type OwlpinPassState, passSummary, type Result, type SettingsTab } from "./shared";

/** The Doc Studio pass (周卡 / 月卡): its status, redeeming a code, where to buy one. */
export function PassPage({ pass: state, onGoto }: { pass: OwlpinPassState; onGoto: (tab: SettingsTab) => void }) {
  const { pass, busy, error } = state;
  const [code, setCode] = useState("");
  const [redeeming, setRedeeming] = useState(false);
  const [result, setResult] = useState<Result | null>(null);

  if (!state.signedIn) {
    return (
      <div className="flex flex-col items-center gap-3 rounded-lg border border-dashed px-6 py-10 text-center">
        <Ticket className="size-6 text-muted-foreground" />
        <p className="text-sm text-muted-foreground">登录云鸮小助账号后可查看和兑换周卡 / 月卡</p>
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
      if (r.kind === "pass") {
        state.setPass({ passUntil: r.passUntil, active: true, trialStarted: false });
        setResult({ ok: true, message: `已开通 ${r.added} 天，有效期至 ${formatPassTime(r.passUntil)}` });
      } else {
        setResult({ ok: true, message: `这是 Ast 点数兑换码，已兑换到 Ast 账户（${r.added} 点，当前 ${r.balance} 点），不是 Doc Studio 周卡 / 月卡` });
      }
    } catch (e) {
      setResult({ ok: false, message: cleanIpcError(e) });
    } finally {
      setRedeeming(false);
    }
  }

  const expired = pass !== null && !pass.active;

  return (
    <section className="space-y-3 rounded-lg border p-4">
      <div className="flex items-start gap-2">
        <div className="space-y-0.5">
          <div className="text-xs text-muted-foreground">当前状态</div>
          <div className={cn("text-base font-semibold", expired && "text-destructive")}>
            {pass ? passSummary(pass) : busy ? "读取中…" : "—"}
          </div>
        </div>
        <Button variant="ghost" size="icon" className="ml-auto size-8" title="刷新" onClick={() => void state.load()}>
          <RefreshCw className={cn(busy && "animate-spin")} />
        </Button>
      </div>
      {pass?.trialStarted && <Notice ok message="已为新账号开通免费试用，到期后购买周卡或月卡即可继续使用" />}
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
        <span className="min-w-0 flex-1">周卡 7 天、月卡 30 天，在有效期内续买会顺延。在店铺购买后自动发码，复制回这里兑换。</span>
        <Button asChild variant="ghost" size="sm" className="-my-1 h-7 shrink-0">
          <a href={PASS_SHOP_URL} target="_blank" rel="noreferrer">
            <ExternalLink /> 购买周卡 / 月卡
          </a>
        </Button>
      </div>
    </section>
  );
}
