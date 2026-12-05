/**
 * Keys typed into the sheet's cell editor (glide-data-grid 6.0.3) that went astray.
 *
 * 1. Typing into a selected cell: the grid opens its editor with the first key, but the editor is
 *    rendered a little later (the first time some 300 ms later: it is loaded lazily, and React waits
 *    before showing a suspended part). Keys pressed before it has focus went to the grid, which opened
 *    the editor again with that key, dropping the ones before it ("100" became "00"); an Enter pressed
 *    then moved the selection away from the editor still to come, losing the edit.
 * 2. The editor ends an edit on Enter / Tab from a setTimeout, which every key it gets schedules,
 *    reading the motion the Enter set. On a busy page the timeout of a key typed just before the
 *    Enter can run after it: it ends the edit with the Enter's motion but without saving.
 *
 * So the keys that matter are held here (taken at the document, before the grid or the editor sees
 * them) and played back in order: from the first key until the editor has focus, the text into the
 * editor; an Enter / Tab / Escape to the editor after the editor's pending timeouts; the keys typed
 * after it, meant for the next cell, back to the grid once the editor has closed (where the first of
 * them starts the same thing over).
 */

/** How long keys are held for an editor that doesn't come (a cell the grid won't edit). */
const HOLD_MS = 2000;

type Held = { key: string; shiftKey: boolean };

const ENDS = new Set(["Enter", "Tab", "Escape"]);
/** Keys held: text, Backspace, and the ones that end the edit. Arrows and the like pass. */
const holds = (e: KeyboardEvent) => !e.metaKey && !e.ctrlKey && !e.altKey && (e.key.length === 1 || e.key === "Backspace" || ENDS.has(e.key));
const isEditor = (el: EventTarget | null): el is HTMLTextAreaElement | HTMLInputElement =>
  (el instanceof HTMLTextAreaElement || el instanceof HTMLInputElement) && el.classList.contains("gdg-input");

/** The session holding keys now (one at a time). */
let active: (() => void) | null = null;

/**
 * Hold keys from now on. `editor`: the editor and the key ending its edit, when the edit is ending
 * already (an Enter typed in it); otherwise the editor is still to come.
 */
function hold(grid: HTMLElement, editor?: { el: HTMLTextAreaElement | HTMLInputElement; ending: Held }) {
  const started = Date.now();
  const held: Held[] = [];
  /** The ending key dispatched here, which the listener lets through. */
  const ours = new WeakSet<Event>();
  let phase: "waiting" | "closing" = "waiting";

  const done = () => {
    document.removeEventListener("keydown", onKey, true);
    document.removeEventListener("focusin", onFocus, true);
    clearTimeout(timer);
    if (active === done) active = null;
  };

  function onKey(e: KeyboardEvent) {
    if (ours.has(e) || e.isComposing || !holds(e)) return;
    const el = document.activeElement;
    // Focus went elsewhere (the chat box…): nothing to hold for.
    if (!(el && (grid.contains(el) || isEditor(el)))) return done();
    // Once the editor has focus (and nothing ended the edit), typing goes to it as usual.
    if (phase === "waiting" && isEditor(el)) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    held.push({ key: e.key, shiftKey: e.shiftKey });
  }

  /** End the edit with `ending`, then hand the keys after it to the grid. */
  function close(el: HTMLTextAreaElement | HTMLInputElement, ending: Held, rest: Held[]) {
    phase = "closing";
    // A macrotask later: after the editor's pending timeouts, and re-rendered with the text it saves.
    setTimeout(() => {
      const ev = new KeyboardEvent("keydown", { ...ending, bubbles: true, cancelable: true });
      ours.add(ev);
      el.dispatchEvent(ev);
      const back = () => {
        const now = document.activeElement;
        if (!now || isEditor(now) || !grid.contains(now)) {
          if (Date.now() - started < HOLD_MS * 2) return void requestAnimationFrame(back);
          return done();
        }
        // Keys typed while the editor closed came after the ones held before.
        const replay = [...rest, ...held.splice(0)];
        done();
        // The first text key starts holding again (from the grid's keydown); the rest are held by it.
        for (const k of replay) now.dispatchEvent(new KeyboardEvent("keydown", { ...k, bubbles: true, cancelable: true }));
      };
      requestAnimationFrame(back);
    }, 0);
  }

  function onFocus(e: FocusEvent) {
    const el = e.target;
    if (phase !== "waiting" || !isEditor(el)) return;
    // After the editor's own focus handling (it puts the caret after the first key), before any key.
    queueMicrotask(() => {
      const end = held.findIndex((k) => ENDS.has(k.key));
      let typed = "";
      /** Backspaces past the held text: they delete what the editor opened with. */
      let backspaces = 0;
      for (const k of end < 0 ? held : held.slice(0, end)) {
        if (k.key !== "Backspace") typed += k.key;
        else if (typed) typed = typed.slice(0, -1);
        else backspaces++;
      }
      if (typed || backspaces) insertTyped(el, typed, backspaces);
      if (end < 0) return done();
      const keys = held.splice(0);
      close(el, keys[end]!, keys.slice(end + 1));
    });
  }

  document.addEventListener("keydown", onKey, true);
  document.addEventListener("focusin", onFocus, true);
  // No editor came (a cell the grid doesn't edit): let go.
  const timer = setTimeout(() => phase === "waiting" && done(), HOLD_MS);
  active = done;
  if (editor) close(editor.el, editor.ending, []);
}

/** Called from the grid's keydown for a key it starts editing with (it opens its editor with it). */
export function startTypeAhead(grid: HTMLElement) {
  if (!active) hold(grid);
}

/**
 * Enter / Tab typed in the cell editor: held for a macrotask (see 2. above). Installed while a sheet
 * that can be edited is shown; returns the uninstall.
 */
export function guardEditorKeys(grid: () => HTMLElement | null): () => void {
  const onKey = (e: KeyboardEvent) => {
    if (active || !e.isTrusted || e.isComposing || e.metaKey || e.ctrlKey || e.altKey) return;
    // Shift+Enter is a line break in the editor.
    if (!(e.key === "Tab" || (e.key === "Enter" && !e.shiftKey))) return;
    const el = e.target;
    const box = grid();
    if (!isEditor(el) || !box) return;
    e.preventDefault();
    e.stopImmediatePropagation();
    hold(box, { el, ending: { key: e.key, shiftKey: e.shiftKey } });
  };
  // Registered before hold()'s listeners, which see what this lets through.
  document.addEventListener("keydown", onKey, true);
  return () => document.removeEventListener("keydown", onKey, true);
}

/**
 * Type text into the cell editor at its caret, the way React's onChange sees typing. `backspaces`:
 * characters before the caret to delete first (a Backspace held before the text).
 */
function insertTyped(el: HTMLTextAreaElement | HTMLInputElement, text: string, backspaces = 0) {
  const end = el.selectionEnd ?? el.value.length;
  const start = Math.max(0, (el.selectionStart ?? end) - (el.selectionStart === el.selectionEnd ? backspaces : 0));
  const setValue = Object.getOwnPropertyDescriptor(Object.getPrototypeOf(el), "value")?.set;
  if (!setValue) return;
  setValue.call(el, el.value.slice(0, start) + text + el.value.slice(end));
  el.setSelectionRange(start + text.length, start + text.length);
  el.dispatchEvent(new Event("input", { bubbles: true }));
}

/**
 * End the cell editor's edit as an Enter would, saving what it holds (before a save or export, which
 * must include it). Resolves once the editor has closed, or right away when none is open.
 */
export function commitOpenEditor(): Promise<void> {
  const el = document.activeElement;
  if (!isEditor(el)) return Promise.resolve();
  return new Promise((resolve) => {
    const started = Date.now();
    // As close() above: after the editor's pending timeouts.
    setTimeout(() => {
      el.dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
      const wait = () => (el.isConnected && document.activeElement === el && Date.now() - started < 1000 ? requestAnimationFrame(wait) : resolve());
      requestAnimationFrame(wait);
    }, 0);
  });
}
