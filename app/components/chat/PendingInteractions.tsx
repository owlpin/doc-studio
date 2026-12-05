import { openInteractions } from "eve/events";
import type { useEveAgent } from "eve/react";
import { MessageCircleQuestion, ShieldAlert } from "lucide-react";
import { useState } from "react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";
import { cn } from "@/lib/utils";

type Agent = ReturnType<typeof useEveAgent>;

/** Approvals and questions the agent is waiting on (e.g. large row deletions, ask_question). */
export function PendingInteractions({ agent }: { agent: Agent }) {
  const pending = openInteractions(agent.view).filter((i) => i.request.kind !== "sign-in" && i.answer === undefined);
  if (pending.length === 0) return null;
  return (
    <div className="mx-auto flex w-full max-w-3xl flex-col gap-2 px-6 pb-2">
      {pending.map((item) => (
        <InteractionCard key={item.interactionId} agent={agent} item={item} />
      ))}
    </div>
  );
}

function InteractionCard({ agent, item }: { agent: Agent; item: ReturnType<typeof openInteractions>[number] }) {
  const [text, setText] = useState("");
  const [sent, setSent] = useState(false);
  const [failed, setFailed] = useState<string | null>(null);
  const disabled = agent.status === "resuming" || sent;
  const { request } = item;
  const options = request.options ?? [];
  const question = request.kind !== "approval";
  // Questions take a typed answer too (eve's ask_question offers no "other" option for that reason).
  const freeform = options.length === 0 || request.allowFreeform === true;
  const described = options.some((o) => o.description);
  const answer = (r: { optionId: string } | { text: string }) => {
    setSent(true);
    setFailed(null);
    agent.respond([{ interactionId: item.interactionId, ...r }]).catch((e: unknown) => {
      setSent(false);
      setFailed(`没有发送成功，请重试${e instanceof Error && e.message ? `（${e.message}）` : ""}`);
    });
  };
  const Icon = question ? MessageCircleQuestion : ShieldAlert;
  return (
    <div
      className={cn(
        "rounded-lg border p-3 text-sm",
        question ? "border-primary/30 bg-primary/5" : "border-amber-500/40 bg-amber-500/5",
      )}
    >
      <div className="mb-2 flex items-start gap-2">
        <Icon className={cn("mt-0.5 size-4 shrink-0", question ? "text-primary" : "text-amber-600")} />
        <div className="min-w-0">
          <div className="font-medium">{request.title ?? (question ? "需要你选择" : "需要你的确认")}</div>
          <p className="whitespace-pre-wrap text-muted-foreground">{request.prompt}</p>
        </div>
      </div>
      <div className="flex flex-col gap-2 pl-6">
        {failed && <p className="text-xs text-destructive">{failed}</p>}
        {options.length > 0 &&
          (described ? (
            // Choices with an explanation: one row each, so the explanation can be read.
            <div className="flex flex-col gap-1.5">
              {options.map((o) => (
                <button
                  key={o.id}
                  type="button"
                  disabled={disabled}
                  onClick={() => answer({ optionId: o.id })}
                  className={cn(
                    "rounded-md border bg-background px-3 py-2 text-left transition-colors hover:border-primary/60 hover:bg-accent disabled:pointer-events-none disabled:opacity-60",
                    o.style === "danger" && "hover:border-destructive/60",
                  )}
                >
                  <div className={cn("font-medium", o.style === "danger" && "text-destructive")}>{o.label}</div>
                  {o.description && <div className="text-xs text-muted-foreground">{o.description}</div>}
                </button>
              ))}
            </div>
          ) : (
            <div className="flex flex-wrap items-center gap-2">
              {options.map((o, i) => (
                <Button
                  key={o.id}
                  size="sm"
                  variant={o.style === "danger" ? "destructive" : o.style === "primary" || (!o.style && i === 0) ? "default" : "outline"}
                  disabled={disabled}
                  onClick={() => answer({ optionId: o.id })}
                >
                  {o.label}
                </Button>
              ))}
            </div>
          ))}
        {freeform && (
          <form
            className="flex w-full gap-2"
            onSubmit={(e) => {
              e.preventDefault();
              if (text.trim()) answer({ text: text.trim() });
            }}
          >
            <Input
              value={text}
              onChange={(e) => setText(e.target.value)}
              placeholder={options.length ? "或者输入你自己的回答…" : "输入回答…"}
              disabled={disabled}
            />
            <Button size="sm" type="submit" disabled={disabled || !text.trim()}>
              回答
            </Button>
          </form>
        )}
      </div>
    </div>
  );
}
