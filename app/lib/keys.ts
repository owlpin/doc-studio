import { bridge } from "@/lib/bridge";

export const isMac = bridge ? bridge.platform === "darwin" : /mac/i.test(navigator.platform);
/** The shortcut modifier: ⌘ on macOS, Ctrl elsewhere. */
export const MOD = isMac ? "⌘" : "Ctrl+";
export const ENTER_KEY = isMac ? "↩" : "Enter";
export const BACKSPACE_KEY = isMac ? "⌫" : "Backspace";

/** ⌘ (macOS) / Ctrl (elsewhere) alone, no Shift or Alt. */
export function modOnly(e: KeyboardEvent): boolean {
  return (isMac ? e.metaKey && !e.ctrlKey : e.ctrlKey && !e.metaKey) && !e.shiftKey && !e.altKey;
}

/** The key event comes from a text field (input, textarea, contenteditable). */
export function typing(e: KeyboardEvent): boolean {
  const el = e.target as HTMLElement | null;
  return Boolean(el && (el.tagName === "INPUT" || el.tagName === "TEXTAREA" || el.isContentEditable));
}

/** The key event comes from a text field with text in it (where ⌘⌫ / Ctrl+Backspace deletes). */
export function typingText(e: KeyboardEvent): boolean {
  if (!typing(e)) return false;
  const el = e.target as HTMLElement;
  const value = el instanceof HTMLInputElement || el instanceof HTMLTextAreaElement ? el.value : el.textContent;
  return Boolean(value);
}

/** A menu, popover or dialog is open (it handles its keys itself). */
export function openLayer(): boolean {
  return Boolean(document.querySelector("[data-radix-popper-content-wrapper], [role='dialog'], [role='menu']"));
}
