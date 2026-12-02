import type { EveMessagePart } from "eve/react";
import { ChevronRight, Loader2 } from "lucide-react";
import { type ReactNode, useMemo } from "react";
import { Markdown } from "@/components/Markdown";
import { useDocActions } from "@/hooks/useDocActions";
import { FILE_TOKEN_PATTERN, splitMentions } from "@/lib/mentions";
import { TOKEN_PATTERN } from "@/lib/selections";
import { cn } from "@/lib/utils";
import { docIcon } from "../docs/docIcon";
import { ToolCard, type ToolPart } from "./ToolCard";

export function MessagePart({ part, role }: { part: EveMessagePart; role: string }) {
  switch (part.type) {
    case "text":
      return role === "user" ? (
        <UserText text={part.text} />
      ) : (
        <AssistantText text={part.text} />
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
      // Looking up a deferred tool (excel_pivot, report_generate, …) is plumbing, not something the user did;
      // the tool it finds gets its own card.
      if ((part as { name?: string }).name === "eve__search") return null;
      return <ToolCard part={part as unknown as ToolPart} />;
    default:
      return null;
  }
}

/** An assistant reply: cell references in it go to that range in the open spreadsheet. */
function AssistantText({ text }: { text: string }) {
  const { revealRange } = useDocActions();
  return <Markdown text={text} onCellRef={revealRange} />;
}

/** A user message, with `@文件名` references shown as links to the documents and selection tokens as chips. */
function UserText({ text }: { text: string }) {
  const { docs, openDoc } = useDocActions();
  const parts = useMemo(() => (text.includes("@") ? splitMentions(text, docs) : [{ text }]), [text, docs]);
  return (
    <p className="whitespace-pre-wrap leading-relaxed">
      {parts.map((p, i) => {
        if (!("doc" in p)) return <WithTokens key={i} text={p.text} />;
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

/** Selection tokens, or files (`[销售.xlsx]`, `[/Users/…/a.xlsx]`). */
const ANY_TOKEN = new RegExp(`${TOKEN_PATTERN.source}|${FILE_TOKEN_PATTERN.source}`, "gu");
const IS_FILE_TOKEN = new RegExp(`^${FILE_TOKEN_PATTERN.source}$`, "u");
const CHIP = "mx-0.5 rounded bg-primary-foreground/15 px-1 align-baseline font-mono text-[0.92em]";

/** Plain text with selection tokens (`[汇总!A7:B10]`) and referenced files set off as chips. */
function WithTokens({ text }: { text: string }) {
  const { revealToken, docs, openDoc } = useDocActions();
  if (!text.includes("[")) return <span>{text}</span>;
  const out: ReactNode[] = [];
  let last = 0;
  for (const m of text.matchAll(ANY_TOKEN)) {
    if (m.index > last) out.push(text.slice(last, m.index));
    last = m.index + m[0].length;
    if (IS_FILE_TOKEN.test(m[0])) {
      const name = m[0].slice(1, -1);
      // A workspace document (the newest of that name) opens; a file from the computer only shows.
      const doc = docs.filter((d) => d.name === name).at(-1);
      out.push(
        doc ? (
          <button
            key={m.index}
            type="button"
            title={`在预览中打开「${name}」`}
            onClick={() => openDoc(doc.id)}
            className={cn(CHIP, "underline-offset-2 hover:underline")}
          >
            {name}
          </button>
        ) : (
          <span key={m.index} className={CHIP} title="从电脑引用的文件">
            {name}
          </span>
        ),
      );
      continue;
    }
    out.push(
      <button
        key={m.index}
        type="button"
        title="跳到这个选区"
        onClick={() => revealToken(m[0])}
        className={cn(CHIP, "underline-offset-2 hover:underline")}
      >
        {m[0].slice(1, -1)}
      </button>,
    );
  }
  if (last < text.length) out.push(text.slice(last));
  return <span>{out}</span>;
}
