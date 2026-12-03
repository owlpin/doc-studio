import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { TooltipProvider } from "@/components/ui/tooltip";
import { App } from "./App";
import { ErrorBoundary } from "./components/ErrorBoundary";
import { PrintView } from "./components/print/PrintView";
import "./styles.css";

/** Last resort when the app itself fails to render: say so instead of a blank window. */
function Crashed({ error, retry }: { error: Error; retry: () => void }) {
  return (
    <div className="flex h-screen flex-col items-center justify-center gap-3 p-8 text-center">
      <p className="text-sm font-medium">界面出错了</p>
      <p className="max-w-md break-words text-xs text-muted-foreground">{error.message}</p>
      <div className="flex gap-2">
        <button type="button" className="rounded-md border px-3 py-1.5 text-xs hover:bg-muted" onClick={retry}>
          重试
        </button>
        <button type="button" className="rounded-md border px-3 py-1.5 text-xs hover:bg-muted" onClick={() => location.reload()}>
          重新加载
        </button>
      </div>
    </div>
  );
}

// `#print=<docId>`: the hidden window that exports a PDF renders only the document, always light.
const printDoc = /^#print=(.+)$/.exec(location.hash)?.[1];

if (printDoc) {
  document.documentElement.dataset.print = "1";
  createRoot(document.getElementById("root")!).render(<PrintView docId={decodeURIComponent(printDoc)} />);
} else {
  // Follow the OS light/dark setting (shadcn themes key off the `.dark` class).
  const media = window.matchMedia("(prefers-color-scheme: dark)");
  const applyTheme = () => document.documentElement.classList.toggle("dark", media.matches);
  applyTheme();
  media.addEventListener("change", applyTheme);

  createRoot(document.getElementById("root")!).render(
    <StrictMode>
      <ErrorBoundary fallback={(error, retry) => <Crashed error={error} retry={retry} />}>
        <TooltipProvider>
          <App />
        </TooltipProvider>
      </ErrorBoundary>
    </StrictMode>,
  );
}
