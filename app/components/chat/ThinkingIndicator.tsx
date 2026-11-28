import { useEffect, useState } from "react";

/** After this long, the line also counts the seconds, so a slow model reads as waiting, not stuck. */
const SHOW_SECONDS_AFTER = 5;

/**
 * The line under the conversation while a turn works and nothing else on screen moves. Mounted
 * fresh for each wait (the panel renders it only then), so its clock starts at each wait.
 */
export function ThinkingIndicator({ label }: { label: string }) {
  const [seconds, setSeconds] = useState(0);
  useEffect(() => {
    const started = Date.now();
    const timer = setInterval(() => setSeconds(Math.floor((Date.now() - started) / 1000)), 1000);
    return () => clearInterval(timer);
  }, []);
  return (
    <div role="status" aria-live="polite" className="flex items-center gap-2 self-start text-sm text-muted-foreground">
      <span className="flex items-center gap-1" aria-hidden>
        {[0, 150, 300].map((delay) => (
          <span key={delay} className="size-1.5 animate-bounce rounded-full bg-current" style={{ animationDelay: `${delay}ms` }} />
        ))}
      </span>
      <span>
        {label}
        {seconds >= SHOW_SECONDS_AFTER && <span className="ml-1 tabular-nums">{seconds} 秒</span>}
      </span>
    </div>
  );
}
