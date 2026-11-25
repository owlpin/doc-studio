import type { EveMessagePart } from "eve/react";
import { ChevronRight } from "lucide-react";
import { Markdown } from "@/components/Markdown";
import { ToolCard, type ToolPart } from "./ToolCard";

export function MessagePart({ part, role }: { part: EveMessagePart; role: string }) {
  switch (part.type) {
    case "text":
      return role === "user" ? (
        <p className="whitespace-pre-wrap leading-relaxed">{part.text}</p>
      ) : (
        <Markdown text={part.text} />
      );
    case "reasoning":
      return (
        <details className="group text-xs text-muted-foreground">
          <summary className="flex cursor-pointer list-none items-center gap-1 select-none">
            <ChevronRight className="size-3 transition-transform group-open:rotate-90" />
            思考过程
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
