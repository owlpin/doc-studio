import { openInteractions } from "eve/events";
import type { useEveAgent } from "eve/react";
import { ShieldAlert } from "lucide-react";
import { useState } from "react";
import { Button } from "@/components/ui/button";
import { Input } from "@/components/ui/input";

type Agent = ReturnType<typeof useEveAgent>;

/** Approvals and questions the agent is waiting on (e.g. large row deletions). */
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
  const disabled = agent.status === "resuming";
  const options = item.request.options ?? [];
  return (
    <div className="rounded-lg border border-amber-500/40 bg-amber-500/5 p-3 text-sm">
      <div className="mb-2 flex items-start gap-2">
        <ShieldAlert className="mt-0.5 size-4 shrink-0 text-amber-600" />
        <div>
          <div className="font-medium">{item.request.kind === "approval" ? "需要你的确认" : "Agent 提问"}</div>
          <p className="text-muted-foreground">{item.request.prompt}</p>
        </div>
      </div>
      <div className="flex flex-wrap items-center gap-2 pl-6">
        {options.map((o, i) => (
          <Button
            key={o.id}
            size="sm"
            variant={i === 0 ? "default" : "outline"}
            disabled={disabled}
            onClick={() => void agent.respond([{ interactionId: item.interactionId, optionId: o.id }])}
          >
            {o.label}
          </Button>
        ))}
        {options.length === 0 && (
          <form
            className="flex w-full gap-2"
            onSubmit={(e) => {
              e.preventDefault();
              if (text.trim()) void agent.respond([{ interactionId: item.interactionId, text: text.trim() }]);
            }}
          >
            <Input value={text} onChange={(e) => setText(e.target.value)} placeholder="输入回答…" disabled={disabled} />
            <Button size="sm" type="submit" disabled={disabled || !text.trim()}>
              回答
            </Button>
          </form>
        )}
      </div>
    </div>
  );
}
