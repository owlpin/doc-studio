import { CheckCircle2, ChevronDown, Loader2, LogIn, XCircle } from "lucide-react";
import { useCallback, useEffect, useRef, useState } from "react";
import { Button } from "@/components/ui/button";
import { bridge, type OwlpinBalance, type SettingsView, type SignInState } from "@/lib/bridge";
import { cn } from "@/lib/utils";

export type Result = { ok: boolean; message: string };

export type SettingsTab = "model" | "credits" | "about";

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

/** Formats Doc Studio credits (neurons are whole numbers; a paid chat can leave the balance slightly negative). */
export const formatCredits = (n: number) => Math.round(n).toLocaleString("zh-CN");

/** "Error invoking remote method 'x': Error: msg" -> "msg" */
export function cleanIpcError(e: unknown): string {
  return String((e as Error).message ?? e).replace(/^Error invoking remote method '[^']+': (Error: )?/, "");
}

export const owlpinSignedIn = (view: SettingsView) => view.owlpin.signedIn && !view.owlpin.expired;

/** The Owlpin credit balance, shared by the model page (one line) and the credits page. */
export function useOwlpinCredits(view: SettingsView | null) {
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

  return { signedIn, balance, setBalance, busy, error, load };
}

export type OwlpinCredits = ReturnType<typeof useOwlpinCredits>;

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
    await bridge.signIn(id);
    // Closed while starting: no one would clear a poll created now. (The sign-in itself goes on
    // in the browser and is saved by the main process.)
    if (!mounted.current) return;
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
