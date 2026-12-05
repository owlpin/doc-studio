import { Check, CheckCircle2, ChevronDown, Loader2, LogIn, XCircle } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { bridge, type OwlpinBalance, type SettingsView, type SignInState } from "@/lib/bridge";
import { cn } from "@/lib/utils";

export type Result = { ok: boolean; message: string };

export type SettingsTab = "model" | "about";

/** A native select with its own chevron, inset from the edge (the browser's arrow hugs the border). */
export function ModelSelect({ className, ...props }: React.ComponentProps<"select">) {
  return (
    <div className={cn("relative min-w-0 flex-1", className)}>
      <select
        {...props}
        className="h-8 w-full appearance-none rounded-md border bg-background pr-8 pl-2 text-sm disabled:opacity-60"
      />
      <ChevronDown className="pointer-events-none absolute top-1/2 right-2.5 size-4 -translate-y-1/2 text-muted-foreground" />
    </div>
  );
}

/** "Error invoking remote method 'x': Error: msg" -> "msg" */
export function cleanIpcError(e: unknown): string {
  return String((e as Error).message ?? e).replace(/^Error invoking remote method '[^']+': (Error: )?/, "");
}

export const owlpinSignedIn = (view: SettingsView) => view.owlpin.signedIn && !view.owlpin.expired;

/**
 * The Owlpin account's credit balance (Owlpin Gateway), shown on the model card. Reloads when the signed-in
 * account changes; `load` refreshes it on demand (e.g. after the user tops up in the browser).
 */
export function useOwlpinBalance(view: SettingsView | null) {
  const signedIn = view ? owlpinSignedIn(view) : false;
  const email = view?.owlpin.email;
  const [balance, setBalance] = useState<OwlpinBalance | null>(null);
  const [busy, setBusy] = useState(false);
  const [error, setError] = useState<string | null>(null);

  const load = useCallback(async () => {
    if (!bridge) return;
    setBusy(true);
    setError(null);
    try {
      setBalance(await bridge.owlpin.balance());
    } catch (e) {
      setError(cleanIpcError(e));
    } finally {
      setBusy(false);
    }
  }, []);

  useEffect(() => {
    if (!signedIn) {
      setBalance(null);
      setError(null);
      return;
    }
    void load();
  }, [signedIn, email, load]);

  return { signedIn, balance, busy, error, load };
}

export type OwlpinBalanceState = ReturnType<typeof useOwlpinBalance>;

/** Browser sign-in for a subscription or the Owlpin account ("owlpin"): start it, poll its state, cancel it. */
export function useBrowserSignIn(id: string, onDone: () => void) {
  const [signIn, setSignIn] = useState<SignInState>({ state: "idle" });
  const poll = useRef<ReturnType<typeof setInterval> | undefined>(undefined);
  const onDoneRef = useRef(onDone);
  onDoneRef.current = onDone;
  const mounted = useRef(true);
  useEffect(() => {
    mounted.current = true;
    return () => {
      mounted.current = false;
      clearInterval(poll.current);
    };
  }, []);

  async function start() {
    if (!bridge) return;
    setSignIn({ state: "waiting" });
    try {
      await bridge.signIn(id);
    } catch (e) {
      if (mounted.current) setSignIn({ state: "error", error: cleanIpcError(e) });
      return;
    }
    // Closed while starting: no one would clear a poll created now. (The sign-in itself goes on
    // in the browser and is saved by the main process.)
    if (!mounted.current) return;
    clearInterval(poll.current);
    poll.current = setInterval(async () => {
      let s: SignInState;
      try {
        s = await bridge!.signInStatus(id);
      } catch (e) {
        s = { state: "error", error: cleanIpcError(e) };
      }
      if (!mounted.current) return;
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
export function BrowserSignIn({ flow, label }: { flow: ReturnType<typeof useBrowserSignIn>; label: string }) {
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

export function Notice({ ok, message }: Result) {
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

/** The heading of a group of model sources on the model page. */
export function GroupHeader({
  title,
  description,
  action,
  className,
}: {
  title: React.ReactNode;
  description?: React.ReactNode;
  action?: React.ReactNode;
  className?: string;
}) {
  return (
    <div className={cn("flex items-end gap-3", className)}>
      <div className="min-w-0 flex-1">
        <div className="flex items-center gap-2 text-[13px] font-semibold">{title}</div>
        {description && <div className="mt-0.5 text-xs text-muted-foreground">{description}</div>}
      </div>
      {action}
    </div>
  );
}

/** The card of a model source: the one in effect stands out from the rest. */
export function sourceCardClass(active: boolean) {
  return cn(
    "scroll-mt-4 space-y-3 rounded-lg border p-4 transition-colors",
    active && "border-emerald-500 bg-emerald-500/[0.04] ring-1 ring-emerald-500/30",
  );
}

/** The DOM id of a model source's card, so the "current source" banner can scroll to it. */
export const sourceCardId = (source: string) => `model-source-${source}`;

/** Scrolls to a model source's card and flashes it. */
export function revealSourceCard(source: string) {
  const el = document.getElementById(sourceCardId(source));
  if (!el) return;
  el.scrollIntoView({ block: "nearest", behavior: "smooth" });
  el.animate(
    [
      { boxShadow: "0 0 0 4px color-mix(in oklab, var(--color-emerald-500) 35%, transparent)" },
      { boxShadow: "0 0 0 0 transparent" },
    ],
    { duration: 1200, easing: "ease-out" },
  );
}

/**
 * The radio mark before a source's name: filled with a check when it is the one in effect, an empty circle that
 * makes it current when it could be used, nothing when it can't be used yet (signed out, no model).
 */
export function ActiveMark({ active, onSelect, disabled }: { active: boolean; onSelect?: () => void; disabled?: boolean }) {
  if (active)
    return (
      <span className="flex size-4 shrink-0 items-center justify-center rounded-full bg-emerald-500 text-white" title="当前使用">
        <Check className="size-3" strokeWidth={3} />
      </span>
    );
  if (!onSelect) return null;
  return (
    <button
      type="button"
      title="设为当前"
      aria-label="设为当前"
      disabled={disabled}
      onClick={onSelect}
      className="size-4 shrink-0 rounded-full border-2 border-muted-foreground/40 transition-colors hover:border-emerald-500 disabled:opacity-50"
    />
  );
}

/** The "current" badge at the end of a source card's title row. */
export function CurrentBadge() {
  return (
    <span className="inline-flex h-5 shrink-0 items-center gap-0.5 rounded-full bg-emerald-500 px-2 text-[11px] font-medium text-white">
      <Check className="size-3" strokeWidth={3} /> 当前使用
    </span>
  );
}
