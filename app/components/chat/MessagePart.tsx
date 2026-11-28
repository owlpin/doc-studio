import type { EveMessagePart } from "eve/react";
import { ChevronRight, Loader2 } from "lucide-react";
import { useMemo } from "react";
import { Markdown } from "@/components/Markdown";
import { useDocActions } from "@/hooks/useDocActions";
import { splitMentions } from "@/lib/mentions";
import { docIcon } from "../docs/docIcon";
import { ToolCard, type ToolPart } from "./ToolCard";

export function MessagePart({ part, role }: { part: EveMessagePart; role: string }) {
  switch (part.type) {
    case "text":
      return role === "user" ? (
        <UserText text={part.text} />
      ) : (
        <Markdown text={part.text} />
      );
    case "reasoning":
      return (
        <details className="group text-xs text-muted-foreground">
          <summary className="flex cursor-pointer list-none items-center gap-1 select-none">
            <ChevronRight className="size-3 transition-transform group-open:rotate-90" />
            {part.state === "streaming" ? (
              <>
                <Loader2 className="size-3 animate-spin" />
                思考中…
              </>
            ) : (
              "思考过程"
            )}
          </summary>
          <p className="mt-1 whitespace-pre-wrap pl-4">{part.text}</p>
        </details>
      );
    case "tool":
      if (part.kind === "control") return null;
      return <ToolCard part={part as unknown as ToolPart} />;
    default:
      return null;
  }
}

/** A user message, with `@文件名` references shown as links to the documents. */
function UserText({ text }: { text: string }) {
  const { docs, openDoc } = useDocActions();
  const parts = useMemo(() => (text.includes("@") ? splitMentions(text, docs) : [{ text }]), [text, docs]);
  return (
    <p className="whitespace-pre-wrap leading-relaxed">
      {parts.map((p, i) => {
        if (!("doc" in p)) return <span key={i}>{p.text}</span>;
        const { Icon } = docIcon(p.doc.format as Parameters<typeof docIcon>[0]);
        return (
          <button
            key={i}
            type="button"
            title={`在预览中打开「${p.doc.name}」`}
            onClick={() => openDoc(p.doc.id)}
            className="mx-0.5 inline-flex items-center gap-1 rounded bg-primary-foreground/15 px-1 align-baseline underline-offset-2 hover:underline"
          >
            <Icon className="size-3.5 shrink-0 self-center" />
            {p.text.slice(1)}
          </button>
        );
      })}
    </p>
  );
}
