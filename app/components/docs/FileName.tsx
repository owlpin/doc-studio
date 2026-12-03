import { splitNameTail } from "@/lib/derived-label";
import { cn } from "@/lib/utils";

/** A file name that truncates in the middle, so names differing only at the end stay apart. */
export function FileName({ name, className }: { name: string; className?: string }) {
  const [head, tail] = splitNameTail(name);
  return (
    <span className={cn("flex min-w-0", className)}>
      <span className="truncate">{head}</span>
      {tail && <span className="shrink-0 whitespace-pre">{tail}</span>}
    </span>
  );
}
