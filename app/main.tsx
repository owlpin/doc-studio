import { StrictMode } from "react";
import { createRoot } from "react-dom/client";
import { TooltipProvider } from "@/components/ui/tooltip";
import { App } from "./App";
import { PrintView } from "./components/print/PrintView";
import "./styles.css";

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
      <TooltipProvider>
        <App />
      </TooltipProvider>
    </StrictMode>,
  );
}
