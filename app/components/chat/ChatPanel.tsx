import { activeTurn } from "eve/events";
import { type EveMessage, useEveAgent } from "eve/react";
import { Check, MessageSquarePlus, MessagesSquare, Plus, Send, Square, Trash2, X } from "lucide-react";
import { DropdownMenu } from "radix-ui";
import { memo, useEffect, useImperativeHandle, useRef, useState, type FormEvent, type KeyboardEvent, type Ref, useMemo } from "react";
import { MentionPicker } from "@/components/chat/MentionPicker";
import { MessagePart } from "@/components/chat/MessagePart";
import { PendingInteractions } from "@/components/chat/PendingInteractions";
import { ThinkingIndicator } from "@/components/chat/ThinkingIndicator";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import { Textarea } from "@/components/ui/textarea";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import { isMac, MOD, modOnly } from "@/lib/keys";
import { InputHistory, type Snap } from "@/lib/input-history";
import { bridge, type DocMeta } from "@/lib/bridge";
import { type ContextSelection, insertToken, type PinnedSelection, retoken, sentSelections, tokenAt, tokenDelete, tokenRangeAt, tokenSegments, tokenStep, withoutTokens } from "@/lib/selections";
import { DOC_DRAG_TYPE, docToken, type FileRef, groupDocs, type MentionRef, mentionQuery, resolveMentions, resolveTypedTokens, startMention } from "@/lib/mentions";
import { type Activity, activityOf, cachedEvents, cacheEvents } from "@/lib/background-sessions";
import { listGroupSessions, loadGroupSession, saveGroupSession, type SessionEntry, sessionGone, titleGroupSession } from "@/lib/saved-session";
import { pendingIndicator } from "@/lib/turn-activity";
import { cn } from "@/lib/utils";
import { CREDITS_SHOP_URL, OWLPIN_BILLING_URL } from "../../../electron/links";


const STATUS_LABEL = {
  idle: "空闲",
  busy: "处理中",
  resuming: "恢复中",
} as const;
const SUGGESTIONS = [
  "这个表格有哪些数据？帮我概括一下",
  "清洗数据：去除空格、去重、统一数字格式",
  "按月统计并画出趋势图",
  "生成一份分析报告",
];
/** With no document open: have the AI write a new file. */
const NEW_FILE_SUGGESTIONS = ["建一个月度预算表：类别、预算、实际、差额，差额用公式", "建一个项目任务跟踪表", "写一份会议通知", "写一份项目周报，包含本周进展、问题和下周计划"];
const WORD_SUGGESTIONS = ["概括这篇文档的要点", "润色全文，让表达更专业", "检查错别字和语病", "把全文翻译成英文"];

const QUICK_ACTIONS = [
  { label: "清洗", prompt: "清洗选中的区域：去除多余空格、统一数字和日期格式" },
  { label: "填充空值", prompt: "合理填充选中区域中的空单元格" },
  { label: "解释", prompt: "解释选中区域的内容（如果是公式，解释它在算什么）" },
  { label: "做图表", prompt: "用选中的数据做一个合适的图表" },
];

const WORD_QUICK_ACTIONS = [
  { label: "润色", prompt: "润色选中的内容，让表达更通顺专业，不改变原意" },
  { label: "精简", prompt: "精简选中的内容，去掉冗余表述" },
  { label: "翻译成英文", prompt: "把选中的内容翻译成英文" },
  { label: "续写", prompt: "在选中内容之后续写一段，保持风格一致" },
];

/** Tools whose output `docId` is a document the agent just edited (opened so the user sees the result). */
const EDITING_TOOLS = new Set([
  "report_generate",
  "excel_transform",
  "excel_edit",
  "excel_format",
  "excel_sheets",
  "excel_lookup",
  "excel_pivot",
  "word_edit",
  "word_format",
]);

export type ChatPanelHandle = {
  /** Put the caret in the chat box (optionally with `text`). */
  focus: (text?: string) => void;
  /** Write a selection's reference token at the caret. */
  insertToken: (token: string) => void;
};

type Props = {
  /** The document group the conversation belongs to (`rootId`, or the general group). */
  groupKey: string;
  /** The group's original document, named in the title bar (none for the general group). */
  groupDoc?: DocMeta;
  docs: DocMeta[];
  activeDoc?: DocMeta;
  /** The selection in the open document right now (sent as `selection`, shown as a dashed chip). */
  selection: ContextSelection | null;
  onClearSelection: () => void;
  /** Selections added to the conversation, from any document; their tokens are in the input (sent as `selections`). */
  pinned: PinnedSelection[];
  /** Files from the computer referenced in the input by their `[路径]` tokens (not in the workspace list). */
  fileRefs: FileRef<DocMeta>[];
  onFileRefs: (next: FileRef<DocMeta>[]) => void;
  /** A message went out with the added selections. */
  onSent: () => void;
  /** The panel is going away with text in the input: hand the draft to the next panel. */
  onCarryDraft: (text: string) => void;
  /** A selection token in the input was clicked: go to that selection in the preview. */
  onRevealSelection: (sel: ContextSelection) => void;
  /** The input's tokens were rewritten for the document open now (file names on or off). */
  onRetoken: (pinned: PinnedSelection[]) => void;
  needsModel: boolean;
  onOpenSettings: () => void;
  /** The agent produced or edited a document: open it (it may belong to another group). */
  onOpenDoc: (docId: string, sessionId: string | undefined) => void;
  /** Text to put in the chat box when it mounts (asked for while switching groups). */
  takePendingFocus: () => string | undefined | null;
  /** Reopen one of the group's earlier conversations. */
  onSwitchSession: (sessionId: string) => void;
  /** Delete one of the group's conversations from its history. */
  onDeleteSession: (sessionId: string) => void;
  /** The panel is going away (another group or conversation): what its conversation was doing. */
  onLeave: (left: { sessionId: string; inbox?: string; activity: Activity | undefined }) => void;
  /** What the conversation on screen is doing now (`undefined`: idle, or the panel went away). */
  onActivity?: (activity: Activity | undefined) => void;
  /** The group was forgotten (its last document removed): the panel must not record sessions under it again. */
  isGroupDropped?: (groupKey: string) => boolean;
  ref?: Ref<ChatPanelHandle>;
};

/**
 * The conversation of one document group. eve binds a hook to one session, so switching groups
 * remounts this component (keyed by group); a turn still running keeps running on the server and
 * is replayed when the group is opened again.
 */
export function ChatPanel({
  groupKey,
  groupDoc,
  docs,
  activeDoc,
  selection,
  onClearSelection,
  pinned,
  fileRefs,
  onFileRefs,
  onSent,
  onCarryDraft,
  onRevealSelection,
  onRetoken,
  needsModel,
  onOpenSettings,
  onOpenDoc,
  takePendingFocus,
  onSwitchSession,
  onDeleteSession,
  onLeave,
  onActivity,
  isGroupDropped,
  ref,
}: Props) {
  // The agent learns which document the user is looking at through clientContext on every turn.
  // Only what the user chose reaches the agent: the open document, this conversation's document, the
  // selections and the files referenced in the message. Never the rest of the workspace.
  const ctxRef = useRef({ activeDoc, selection, groupDoc });
  ctxRef.current = { activeDoc, selection, groupDoc };
  /** The selections the message being sent carries (taken when it is submitted). */
  const selectionsRef = useRef<ReturnType<typeof sentSelections>>([]);
  /** Documents the message being sent refers to with `@文件名`. */
  const refsRef = useRef<MentionRef[]>([]);
  /** The last message sent and what it referenced, for sending it again in a new conversation. */
  const lastSent = useRef<{ text: string; refs: MentionRef[]; selections: ReturnType<typeof sentSelections> } | null>(null);

  const [savedSession] = useState(() => loadGroupSession(groupKey));
  // Still streaming after its group was dropped: recording the session would bring the group back.
  const droppedRef = useRef(isGroupDropped);
  droppedRef.current = isGroupDropped;
  const dropped = () => droppedRef.current?.(groupKey) ?? false;

  // Same-origin in both modes: Vite proxies /eve/v1 in dev, the app:// protocol in production.
  // Shown at once from the events of the last time this conversation was on screen; eve catches up after them.
  const [initialEvents] = useState(() => (savedSession ? cachedEvents(savedSession.sessionId) : undefined) ?? []);
  /** The first message, naming the conversation in the history list once its session exists. */
  const titleRef = useRef<string | null>(null);
  const agent = useEveAgent({
    initialEvents,
    initialSession: savedSession,
    resume: Boolean(savedSession),
    onSessionChange: (s) => {
      if (dropped()) return;
      saveGroupSession(groupKey, s);
      if (s && titleRef.current) {
        titleGroupSession(groupKey, s.sessionId, titleRef.current);
        titleRef.current = null;
      }
    },
    prepareSend: (input) => {
      const { activeDoc: a, selection: sel, groupDoc: g } = ctxRef.current;
      return {
        ...input,
        clientContext: {
          activeDoc: a ? { docId: a.id, name: a.name, format: a.format } : null,
          ...(g ? { sessionDoc: { docId: g.id, name: g.name } } : {}),
          selection: sel?.ref ?? null,
          ...(refsRef.current.length ? { refs: refsRef.current } : {}),
          ...(selectionsRef.current.length
            ? {
                selections: selectionsRef.current.map((s) => ({
                  docId: s.docId,
                  name: s.docName,
                  format: s.format,
                  ref: s.ref,
                  ...(s.token ? { token: s.token } : {}),
                })),
              }
            : {}),
        },
      };
    },
  });

  // Questions made from the open spreadsheet's columns ("按「部门」统计「工资」合计"), for an empty chat.
  const [tableSuggestions, setTableSuggestions] = useState<{ docId: string; list: string[] } | null>(null);
  const suggestFor = activeDoc?.format === "excel" && agent.messages.length === 0 ? activeDoc.id : null;
  useEffect(() => {
    if (!suggestFor || !bridge) return;
    let live = true;
    bridge
      .suggestions(suggestFor)
      .then((list) => live && setTableSuggestions({ docId: suggestFor, list }))
      .catch(() => {}); // the fixed suggestions stay
    return () => {
      live = false;
    };
  }, [suggestFor]);
  // Recording the website demo (scripts/demo/record.mjs, hash "demo-record"): expose the conversation to the recorder.
  useEffect(() => {
    if (location.hash.includes("demo-record")) (window as unknown as { __demoMessages: unknown }).__demoMessages = agent.messages;
  }, [agent.messages]);

  const [input, setInput] = useState("");
  const inputRef = useRef<HTMLTextAreaElement>(null);
  const backdropRef = useRef<HTMLDivElement>(null);
  // The input's own undo history: code changes its value too (tokens, @ references), which native undo can't follow.
  const history = useRef(new InputHistory());
  /** The text and caret before an IME composition (recorded as one step when it ends). */
  const composeBase = useRef<Snap | null>(null);
  const snapNow = (): Snap => {
    const el = inputRef.current;
    const text = el?.value ?? input;
    return { text, caret: el?.selectionStart ?? text.length };
  };
  /** Change the input as an undoable step (`kind: "type"` joins a burst of typing into one). */
  function changeInput(text: string, caret: number, kind: "type" | "edit" = "edit", before: Snap = { text: input, caret: inputRef.current?.selectionStart ?? input.length }) {
    history.current.record(before, { text, caret }, kind);
    setInput(text);
  }
  function restoreInput(snap: Snap | null) {
    if (!snap) return;
    setInput(snap.text);
    setMention(null);
    setCaret(snap.caret);
  }
  const undoInput = () => restoreInput(history.current.undo(snapNow()));
  const redoInput = () => restoreInput(history.current.redo(snapNow()));
  // Edit menu ⌘Z / ⇧⌘Z (the menu takes the keys before the page sees them) while the input has the focus.
  const editRef = useRef({ undoInput, redoInput });
  editRef.current = { undoInput, redoInput };
  useEffect(
    () =>
      bridge?.onEditCommand((cmd) => {
        if (document.activeElement !== inputRef.current) return;
        if (cmd === "undo") editRef.current.undoInput();
        else editRef.current.redoInput();
      }),
    [],
  );
  // The `@` picker while typing a reference.
  /** `replace`: the picker was opened by clicking a file token, and the pick takes that token's place. */
  const [mention, setMention] = useState<{ start: number; query: string; index: number; replace?: [number, number] } | null>(null);
  const activeId = activeDoc?.id ?? null;
  const mentionDocs = useMemo(
    () => (mention ? groupDocs(docs, mention.query, activeId).slice(0, 80) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [mention?.query, docs, activeId],
  );

  function setCaret(at: number) {
    requestAnimationFrame(() => {
      inputRef.current?.focus();
      inputRef.current?.setSelectionRange(at, at);
    });
  }

  function focus(text?: string) {
    if (text !== undefined) changeInput(text, text.length);
    requestAnimationFrame(() => {
      const el = inputRef.current;
      el?.focus();
      if (text !== undefined) el?.setSelectionRange(text.length, text.length);
    });
  }
  function insertSelectionToken(token: string) {
    const el = inputRef.current;
    const value = el?.value ?? input;
    const caret = el && document.activeElement === el ? el.selectionStart : (el?.selectionEnd ?? value.length);
    const next = insertToken(value, caret, token);
    changeInput(next.text, next.caret, "edit", { text: value, caret });
    setMention(null);
    setCaret(next.caret);
  }
  useImperativeHandle(ref, () => ({ focus, insertToken: insertSelectionToken }));
  // A token names its file unless that is the document open now: rewrite them when it changes (also a
  // draft carried over from another group, written in after this panel mounted).
  useEffect(() => {
    const el = inputRef.current;
    const focused = el !== null && document.activeElement === el;
    const next = retoken(input, el?.selectionStart ?? input.length, pinned, activeDoc?.id);
    if (!next) return;
    setInput(next.text);
    onRetoken(next.pinned);
    if (focused) setCaret(next.caret);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [activeDoc?.id, input, pinned]);
  // Leaving with a draft (the user went to another group's document, e.g. to select something there): it moves along.
  const draftRef = useRef({ input, pinned, onCarryDraft });
  draftRef.current = { input, pinned, onCarryDraft };
  useEffect(
    () => () => {
      const d = draftRef.current;
      if (d.input.trim()) d.onCarryDraft(d.input);
    },
    [],
  );
  useEffect(() => {
    const pending = takePendingFocus();
    if (pending !== null) focus(pending);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Open, update or close the picker for the text and caret. */
  function syncMention(text: string, caret: number) {
    const q = mentionQuery(text, caret);
    setMention((m) => {
      // Opened from a token: stays until the text changes or the caret leaves the token.
      if (m?.replace && !q && text === input && caret >= m.replace[0] && caret <= m.replace[1]) return m;
      return q ? { ...q, index: m && m.start === q.start && m.query === q.query ? m.index : 0 } : null;
    });
  }

  /**
   * Put `[文件名]` / `[路径]` tokens for `picks` in the place of [from, to) (the `@query` typed, or
   * nothing), and remember which document each token means.
   */
  function insertFileTokens(picks: DocMeta[], from: number, to: number) {
    const refs = picks.map((doc) => ({ token: docToken(doc), doc }));
    let text = input.slice(0, from) + input.slice(to);
    let at = from;
    for (const r of refs) ({ text, caret: at } = insertToken(text, at, r.token));
    onFileRefs([...fileRefs.filter((p) => !refs.some((r) => r.token === p.token)), ...refs]);
    changeInput(text, at, "edit", { text: input, caret: to });
    setMention(null);
    setCaret(at);
    return at;
  }

  /** Replace the `@query` starting at `start` (up to the caret) with a reference to `doc`. */
  function pickMention(doc: DocMeta) {
    const range = pickRange();
    if (range) insertFileTokens([doc], ...range);
  }

  /** What a pick replaces: the clicked token, or the `@query` up to the caret. */
  function pickRange(): [number, number] | undefined {
    if (!mention) return undefined;
    if (mention.replace) return mention.replace;
    const caret = inputRef.current?.selectionStart ?? input.length;
    return [mention.start, Math.max(caret, mention.start + 1)];
  }

  /** Insert a reference at the caret (the "@" button / a document dropped on the input). */
  function mentionAtCaret(doc?: DocMeta) {
    const caret = inputRef.current?.selectionStart ?? input.length;
    if (doc) {
      insertFileTokens([doc], caret, caret);
      return;
    }
    const at = startMention(input, caret);
    changeInput(at.text, at.caret);
    setMention({ start: at.caret - 1, query: "", index: 0 });
    setCaret(at.caret);
  }

  async function importAndMention() {
    const range = pickRange();
    setMention(null);
    const picks = (await bridge?.referenceDialog()) ?? [];
    let at = inputRef.current?.selectionStart ?? input.length;
    // All of them, as `[路径]` tokens in the place of the `@` typed (or of the token clicked).
    if (picks.length && range) at = insertFileTokens(picks, ...range);
    else setCaret(at);
    // The caret set while the file dialog still had focus doesn't stick: again once the window is back.
    window.addEventListener("focus", () => setCaret(at), { once: true });
  }

  const scrollerRef = useRef<HTMLDivElement>(null);
  const resuming = agent.status === "resuming";
  // A saved session the server no longer has would stay "resuming": drop it and start afresh.
  const newSessionRef = useRef(agent.newSession);
  newSessionRef.current = agent.newSession;
  useEffect(() => {
    if (!savedSession) return;
    let cancelled = false;
    void sessionGone(savedSession.sessionId).then((gone) => {
      if (!gone || cancelled) return;
      if (!dropped()) saveGroupSession(groupKey, undefined);
      newSessionRef.current();
    });
    return () => {
      cancelled = true;
    };
  }, [savedSession, groupKey]);
  /**
   * The open turn can't be stopped: the server no longer runs it (e.g. a dev server restarted mid
   * turn), so its events end mid-way and nothing will ever close it. Set when cancelling fails.
   */
  const [stuckSession, setStuckSession] = useState<string | null>(null);
  const stuck = stuckSession !== null && stuckSession === agent.session?.sessionId;
  const startNewSession = () => {
    // a conversation still working goes on in the background
    leave();
    seenCalls.current.clear();
    agent.newSession();
  };
  const turnOpen = activeTurn(agent.view) !== undefined && !stuck;
  // Menu ⌘N / ⌘L, through a ref to this render's handlers.
  const menuActions = useRef({ newSession: startNewSession, focusChat: () => focus() });
  menuActions.current = { newSession: startNewSession, focusChat: () => focus() };
  useEffect(
    () =>
      bridge?.onMenuCommand((cmd) => {
        if (cmd === "newSession") menuActions.current.newSession();
        else if (cmd === "focusChat") menuActions.current.focusChat();
      }),
    [],
  );
  const cancelTurn = () => {
    const id = agent.session?.sessionId ?? null;
    agent.cancel().catch((error: unknown) => {
      console.warn("[doc-studio] cancelling the turn failed", error);
      setStuckSession(id);
    });
  };
  // A line under the conversation whenever the turn works but nothing on screen moves.
  const pending = pendingIndicator(agent.messages, {
    working: !stuck && !resuming && (turnOpen || agent.status === "busy"),
    waitingOnUser: activityOf(agent) === "waiting",
  });

  /** The session errored as no longer usable: nothing more will happen in it. */
  const inactive = agent.error ? INACTIVE_SESSION.test(agent.error.message) : false;
  /** Stuck or inactive: whatever its events say, it will never finish, so it isn't busy (nor waiting). */
  const dead = stuck || inactive;
  const deadRef = useRef(dead);
  deadRef.current = dead;
  // The preview holds saves back while a turn may still be writing to the document.
  const liveActivity = dead ? undefined : agent.status === "resuming" ? "busy" : activityOf(agent);
  const onActivityRef = useRef(onActivity);
  onActivityRef.current = onActivity;
  useEffect(() => onActivityRef.current?.(liveActivity), [liveActivity]);
  useEffect(() => () => onActivityRef.current?.(undefined), []);

  // Leaving: keep the events for switching back, and say whether the conversation is still working.
  const latest = useRef(agent);
  latest.current = agent;
  const onLeaveRef = useRef(onLeave);
  onLeaveRef.current = onLeave;
  function leave() {
    const a = latest.current;
    const sessionId = a.session?.sessionId;
    if (!sessionId) return;
    cacheEvents(sessionId, a.events);
    onLeaveRef.current({
      sessionId,
      ...(a.session?.inbox ? { inbox: a.session.inbox } : {}),
      // still catching up: unknown, so follow it in the background to find out; a stuck or
      // inactive one never settles, so it isn't followed at all
      activity: deadRef.current ? undefined : a.status === "resuming" ? "busy" : activityOf(a),
    });
  }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => () => leave(), []);


  // Follow new output only while the user is at the bottom (so scrolling up to read isn't undone
  // on every token), and at most once per frame.
  const stickRef = useRef(true);
  const lastCount = useRef(0);
  useEffect(() => {
    const sent = agent.messages.length > lastCount.current && agent.messages.at(-1)?.role === "user";
    lastCount.current = agent.messages.length;
    if (!stickRef.current && !sent) return;
    // To the scroller's real end (scrollIntoView on a marker stops short of the bottom padding, so a
    // user scrolling to the very bottom was pulled back on every token).
    const frame = requestAnimationFrame(() => {
      const el = scrollerRef.current;
      if (el) el.scrollTop = el.scrollHeight;
    });
    return () => cancelAnimationFrame(frame);
  }, [agent.messages, resuming]);

  // Auto-open documents produced by tools (new versions, workbooks, reports).
  const seenCalls = useRef(new Set<string>());
  // A resumed session publishes its whole replay at once, after `resuming` has ended: until that
  // first update, everything is history.
  const replaying = useRef(Boolean(savedSession));
  const sessionIdRef = useRef(agent.session?.sessionId);
  sessionIdRef.current = agent.session?.sessionId;
  useEffect(() => {
    // Replayed history (restoring after a restart or switching back) must not jump between documents.
    const history = replaying.current || resuming;
    if (!resuming) replaying.current = false;
    for (const m of agent.messages)
      for (const p of m.parts) {
        if (p.type !== "tool" || p.state !== "completed" || seenCalls.current.has(p.callId)) continue;
        seenCalls.current.add(p.callId);
        if (history) continue;
        const out = p.output as Record<string, unknown> | undefined;
        // New documents, and documents the agent just edited (so the user sees the result).
        // excel_chart edits the workbook only when it put the chart in it.
        const edited = EDITING_TOOLS.has(p.name) || (p.name === "excel_chart" && Boolean(out?.chartSheet));
        const produced = (out?.newDocId ?? (edited ? out?.docId : undefined)) as string | undefined;
        if (produced) onOpenDoc(produced, sessionIdRef.current);
      }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [agent.messages, resuming]);

  /** A message to send again once the new conversation (started for it) is ready. */
  const [resend, setResend] = useState<string | null>(null);
  /** The conversation can't take messages any more: start a new one and send the last message there. */
  const resendInNewSession = () => {
    const lastUser = [...agent.messages].reverse().find((m) => m.role === "user");
    const text = lastUser?.parts.map((p) => (p.type === "text" ? p.text : "")).join("").trim() ?? "";
    startNewSession();
    if (text) setResend(text);
  };
  useEffect(() => {
    if (resend === null || agent.session || agent.messages.length > 0 || resuming) return;
    const t = resend;
    setResend(null);
    submit(t, { resend: true });
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [resend, agent.session, agent.messages.length, resuming]);

  /**
   * `preset`: a quick action or suggestion sent instead of what's typed. It is about the selections and
   * files referenced in the input, so it carries those; the rest of what was typed stays as a draft.
   */
  function submit(text = input, opts: { resend?: boolean; preset?: boolean } = {}) {
    const t = text.trim();
    const from = opts.preset ? input : t;
    if (!t || resuming || stuck) return;
    if (agent.messages.length === 0) titleRef.current = t;
    // Sent again in a new conversation: the files and selections it referenced were cleared when it was
    // first sent, so it carries what it carried then (and leaves the input and its references alone).
    const last = lastSent.current;
    if (opts.resend && last?.text === t) {
      refsRef.current = last.refs;
      selectionsRef.current = last.selections;
      agent.send(t).catch((error: unknown) => console.warn("[doc-studio] sending failed", error));
      return;
    }
    // `[文件名]` / `[路径]` tokens in the order they appear (picked, or a document's name typed by hand), then
    // any `@文件名` typed by hand.
    const picked = fileRefs
      .map((r) => ({ at: from.indexOf(r.token), docId: r.doc.id, name: r.doc.name, format: r.doc.format, token: r.token, ...(r.doc.external ? { external: true as const } : {}) }))
      .filter((x) => x.at >= 0);
    const typed = resolveTypedTokens(from, docs).filter((t) => !picked.some((p) => p.token === t.token));
    const tokenRefs: MentionRef[] = [...picked, ...typed]
      .sort((a, b) => a.at - b.at)
      .filter((r, i, all) => all.findIndex((o) => o.docId === r.docId) === i)
      .map(({ at: _at, ...ref }) => ref);
    refsRef.current = [...tokenRefs, ...resolveMentions(t, docs).filter((m) => !tokenRefs.some((r) => r.docId === m.docId))];
    selectionsRef.current = sentSelections(pinned, from, selection);
    lastSent.current = { text: t, refs: refsRef.current, selections: selectionsRef.current };
    if (pinned.length || fileRefs.length) onSent();
    setMention(null);
    setInput(opts.preset ? withoutTokens(input, [...pinned.map((p) => p.token), ...fileRefs.map((r) => r.token)]) : "");
    history.current.reset();
    // A refused send also shows up as agent.error (rendered below): only keep it out of the console.
    agent.send(t).catch((error: unknown) => console.warn("[doc-studio] sending failed", error));
  }

  function onKeyDown(event: KeyboardEvent<HTMLTextAreaElement>) {
    // ⌘Z / ⇧⌘Z (Ctrl+Z / Ctrl+Y elsewhere) when the Edit menu doesn't take them first (e.g. in a browser).
    if (!event.nativeEvent.isComposing && event.key.toLowerCase() === "z" && modOnly(event.nativeEvent)) {
      event.preventDefault();
      return undoInput();
    }
    const redoKey = isMac
      ? event.metaKey && event.shiftKey && !event.altKey && !event.ctrlKey && event.key.toLowerCase() === "z"
      : event.ctrlKey && !event.metaKey && !event.altKey && (event.key.toLowerCase() === "y" || (event.shiftKey && event.key.toLowerCase() === "z"));
    if (!event.nativeEvent.isComposing && redoKey) {
      event.preventDefault();
      return redoInput();
    }
    if (mention && !event.nativeEvent.isComposing) {
      const count = mentionDocs.length + 1; // + "从电脑选择文件…"
      const move = (d: number) => setMention({ ...mention, index: (mention.index + d + count) % count });
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        return move(event.key === "ArrowDown" ? 1 : -1);
      }
      // Enter on "@word" that matches no document ("发给 @all") sends the message; the file dialog is
      // for "@" alone, Tab, or the item chosen with the arrows from a list.
      const noMatch = event.key === "Enter" && mentionDocs.length === 0 && mention.query !== "";
      if ((event.key === "Enter" || event.key === "Tab") && !noMatch) {
        event.preventDefault();
        const doc = mentionDocs[mention.index]?.doc;
        return doc ? pickMention(doc) : void importAndMention();
      }
      if (event.key === "Escape") {
        event.preventDefault();
        return setMention(null);
      }
    }
    // Selection tokens move and delete as one piece.
    if (inputTokens.length && !event.nativeEvent.isComposing && !event.metaKey && !event.ctrlKey && !event.altKey) {
      const el = event.currentTarget;
      const { selectionStart: a, selectionEnd: b, value } = el;
      if (event.key === "ArrowLeft" || event.key === "ArrowRight") {
        const dir = event.key === "ArrowLeft" ? -1 : 1;
        const backward = el.selectionDirection === "backward";
        if (event.shiftKey) {
          const focus = a !== b && backward ? a : a !== b ? b : a;
          const anchor = focus === a ? b : a;
          const next = tokenStep(value, inputTokens, focus, dir);
          if (next !== undefined) {
            event.preventDefault();
            el.setSelectionRange(Math.min(anchor, next), Math.max(anchor, next), next < anchor ? "backward" : "forward");
          }
        } else if (a === b) {
          const next = tokenStep(value, inputTokens, a, dir);
          if (next !== undefined) {
            event.preventDefault();
            el.setSelectionRange(next, next);
          }
        }
        return;
      }
      if ((event.key === "Backspace" || event.key === "Delete") && a === b && !event.shiftKey) {
        const next = tokenDelete(value, inputTokens, a, event.key === "Backspace" ? -1 : 1);
        if (next) {
          event.preventDefault();
          changeInput(next.text, next.caret, "edit", { text: value, caret: a });
          setMention(null);
          setCaret(next.caret);
        }
        return;
      }
    }
    if (event.key === "Escape" && turnOpen && !event.nativeEvent.isComposing) {
      event.preventDefault();
      return cancelTurn();
    }
    if (event.key === "Enter" && !event.shiftKey && !event.nativeEvent.isComposing) {
      event.preventDefault();
      submit();
    }
  }

  const chosen = sentSelections(pinned, input, selection);
  /** Tokens of added selections present in the input (highlighted there). */
  const inputTokens = [...pinned.map((p) => p.token), ...fileRefs.map((r) => r.token)].filter((t) => input.includes(t));
  const quickActions = chosen.length && chosen.every((s) => s.format === "word") ? WORD_QUICK_ACTIONS : QUICK_ACTIONS;
  const livePinned = selection !== null && pinned.some((s) => s.key === selection.key && input.includes(s.token));

  return (
    <section className="flex min-w-0 flex-1 flex-col">
      {/* Chat title bar (drags the window on macOS, where the OS title bar is hidden) */}
      <div className={cn("flex h-13 shrink-0 items-center gap-2 px-3", isMac && "[-webkit-app-region:drag]")}>
        <span className="shrink-0 text-sm font-medium">对话</span>
        {groupDoc && (
          <span className="min-w-0 truncate text-sm text-muted-foreground" title={`这段对话属于「${groupDoc.name}」`}>
            · {groupDoc.name}
          </span>
        )}
        {agent.status !== "idle" && (
          <Badge variant={agent.status === "busy" ? "default" : "secondary"} className="shrink-0 font-normal">
            {STATUS_LABEL[agent.status]}
          </Badge>
        )}
        {!bridge && <span className="truncate text-xs text-amber-600">浏览器模式：文件功能仅在桌面应用中可用</span>}
        <div className="ml-auto flex shrink-0 items-center gap-0.5 [-webkit-app-region:no-drag]">
          <HistoryMenu groupKey={groupKey} current={agent.session?.sessionId} onSelect={onSwitchSession} onDelete={onDeleteSession} />
          <Tooltip>
            <TooltipTrigger asChild>
              <Button
                variant="ghost"
                size="icon-sm"
                aria-label="新会话"
                onClick={startNewSession}
              >
                <MessageSquarePlus />
              </Button>
            </TooltipTrigger>
            <TooltipContent>{`${groupDoc ? "为这个文档开始新会话" : "新会话"}（${MOD}N）`}</TooltipContent>
          </Tooltip>
        </div>
      </div>
      <div
        className="min-w-0 flex-1 overflow-x-hidden overflow-y-auto"
        ref={scrollerRef}
        onScroll={(e) => {
          const el = e.currentTarget;
          stickRef.current = el.scrollHeight - el.scrollTop - el.clientHeight < 24;
        }}
        // Scrolling up stops following at once, before the next token could pull the view back down.
        onWheel={(e) => {
          if (e.deltaY < 0) stickRef.current = false;
        }}
      >
        <div className="mx-auto flex max-w-3xl min-w-0 flex-col gap-4 px-6 py-6 [overflow-wrap:anywhere]">
          {agent.messages.length === 0 && needsModel && (
            <div className="mx-auto mt-6 flex w-full max-w-xl items-center gap-3 rounded-lg border border-primary/30 bg-primary/5 px-4 py-3 text-sm">
              <div className="min-w-0 flex-1">
                <div className="font-medium">接入模型，开始使用</div>
                <div className="text-xs text-muted-foreground">推荐添加 DeepSeek、通义千问等官方 API Key；也可以先登录 Owlpin Gateway 测试账号体验。</div>
              </div>
              <Button size="sm" className="shrink-0" onClick={onOpenSettings}>
                去设置
              </Button>
            </div>
          )}
          {agent.messages.length === 0 && !resuming && (
            <div className={cn("flex flex-col items-center gap-4 text-center", needsModel ? "mt-[12vh]" : "mt-[18vh]")}>
              <div className="text-lg font-semibold">{activeDoc ? "今天想处理哪个文档？" : "今天想处理什么？"}</div>
              <p className="flex max-w-full min-w-0 text-sm text-muted-foreground">
                {activeDoc ? (
                  <>
                    <span className="shrink-0">当前文档：</span>
                    <span className="truncate" title={activeDoc.name}>
                      {activeDoc.name}
                    </span>
                  </>
                ) : (
                  "导入或拖入一个 Excel / CSV / Word 文件，或者让 AI 新写一个："
                )}
              </p>
              <div className="flex max-w-xl flex-wrap justify-center gap-2">
                {(!activeDoc
                  ? NEW_FILE_SUGGESTIONS
                  : activeDoc.format === "word"
                    ? WORD_SUGGESTIONS
                    : tableSuggestions && tableSuggestions.docId === activeDoc?.id && tableSuggestions.list.length
                      ? tableSuggestions.list
                      : SUGGESTIONS
                ).map((s) => (
                  <Button key={s} variant="outline" size="sm" className="font-normal" onClick={() => submit(s, { preset: true })}>
                    {s}
                  </Button>
                ))}
              </div>
            </div>
          )}
          {agent.messages.map((message) => (
            <ChatMessage key={message.id} message={message} />
          ))}
          {pending && <ThinkingIndicator key={pending.label} label={pending.label} />}
          {stuck && (
            <div className="my-3 flex items-center gap-3 rounded-lg border border-destructive/40 bg-destructive/5 px-3 py-2 text-sm">
              <div className="min-w-0 flex-1">这个对话的后台任务已经中断（应用重启时还没完成），无法继续，也无法停止。AI 已经做的修改不受影响。</div>
              <Button size="sm" className="shrink-0" onClick={startNewSession}>
                开始新会话
              </Button>
            </div>
          )}
          {agent.error && inactive && (
            <div className="flex items-center gap-3 rounded-md border border-destructive/40 bg-destructive/5 px-3 py-2 text-sm">
              <div className="min-w-0 flex-1 text-destructive">这个对话已经结束（后台服务重启过），不能再发消息了。AI 已经做的修改和保存的文档不受影响。</div>
              <Button size="sm" className="shrink-0" onClick={resendInNewSession}>
                在新会话中重新发送
              </Button>
            </div>
          )}
          {agent.error && !inactive && (
            <div className="rounded-md border border-destructive/40 bg-destructive/5 px-3 py-2 text-sm text-destructive">
              {readableError(agent.error.message)}
              {MODEL_BUSY.test(agent.error.message) && <span className="ml-1">可以稍后再试。</span>}
              {NO_CREDITS.test(agent.error.message) ? (
                <>
                  <a href={OWLPIN_BILLING_URL} target="_blank" rel="noreferrer" className="ml-2 underline">
                    去充值
                  </a>
                  <a href={CREDITS_SHOP_URL} target="_blank" rel="noreferrer" className="ml-2 underline">
                    购买兑换码
                  </a>
                </>
              ) : (
                /API_KEY|API Key|model connection|login|尚未配置模型|尚未登录|已过期|已失效|请先登录|Base URL|401|403|没有这个模型/i.test(
                  agent.error.message,
                ) && (
                  <button type="button" className="ml-2 underline" onClick={onOpenSettings}>
                    去设置
                  </button>
                )
              )}
            </div>
          )}
        </div>
      </div>

      <PendingInteractions agent={agent} />

      <form
        onSubmit={(e: FormEvent) => {
          e.preventDefault();
          submit();
        }}
        className="mx-auto w-full max-w-3xl px-6 pb-5"
      >
        {chosen.length > 0 && (
          <div className="mb-1.5 flex flex-wrap gap-1.5">
            {quickActions.map((q) => (
              <Button
                key={q.label}
                type="button"
                variant="outline"
                size="xs"
                className="h-6 rounded-full px-2.5 text-xs font-normal"
                disabled={resuming}
                onClick={() => submit(q.prompt, { preset: true })}
              >
                {q.label}
              </Button>
            ))}
          </div>
        )}
        {activeDoc && (
          <div className="mb-1.5 flex min-w-0 flex-wrap items-center gap-1 text-xs text-muted-foreground">
            <span className="shrink-0">上下文：</span>
            <span className="truncate font-medium text-foreground" title={activeDoc.name}>
              {activeDoc.name}
            </span>
            {selection && !livePinned && (
              <span
                className="flex min-w-0 items-center gap-0.5 rounded bg-primary/10 py-0.5 pr-0.5 pl-1.5 font-mono text-foreground"
                title={selection.title}
              >
                <span className="truncate">{selection.label}</span>
                <button type="button" aria-label="不使用选区" className="rounded p-0.5 hover:bg-primary/15" onClick={onClearSelection}>
                  <X className="size-3" />
                </button>
              </span>
            )}
          </div>
        )}
        <div data-tour="chat-input" className="relative flex items-end gap-1 rounded-xl border bg-card p-2 shadow-xs focus-within:ring-[3px] focus-within:ring-ring/30">
          {mention && (
            <MentionPicker
              rows={mentionDocs}
              index={mention.index}
              onHover={(index) => setMention({ ...mention, index })}
              onPick={(d) => pickMention(d)}
              onImport={() => void importAndMention()}
            />
          )}
          <Tooltip>
            <TooltipTrigger asChild>
              <Button
                type="button"
                variant="ghost"
                size="icon"
                aria-label="引用文件"
                className="text-muted-foreground"
                disabled={resuming}
                onMouseDown={(e) => e.preventDefault()}
                onClick={() => mentionAtCaret()}
              >
                <Plus />
              </Button>
            </TooltipTrigger>
            <TooltipContent>引用文件（也可输入 @ 或把左侧文档拖进来）</TooltipContent>
          </Tooltip>
          <div className="relative min-w-0 flex-1">
            {/* Highlights for selection tokens, drawn behind the (transparent-backed) textarea in the same layout. */}
            {inputTokens.length > 0 && (
              <div
                ref={backdropRef}
                aria-hidden
                title="点击引用可跳到对应位置"
                // Same scrollbar gutter as the textarea, so its lines wrap at the same width once that scrolls.
                className="pointer-events-none absolute inset-0 overflow-hidden px-3 py-2 text-base break-words whitespace-pre-wrap text-transparent [scrollbar-gutter:stable] md:text-sm"
              >
                {tokenSegments(input, inputTokens).map((seg, k) =>
                  seg.token ? (
                    <mark
                      key={k}
                      className={cn(
                        "rounded-sm text-transparent [box-decoration-break:clone] shadow-[0_0_0_1px]",
                        // The document open now (or a selection in it): blue; other files: grey.
                        pinned.some((p) => p.token === seg.text && p.docId === activeDoc?.id) ||
                          fileRefs.some((r) => r.token === seg.text && r.doc.id === activeDoc?.id)
                          ? "bg-sky-500/20 shadow-sky-500/50"
                          : "bg-muted-foreground/15 shadow-muted-foreground/30",
                      )}
                    >
                      {seg.text}
                    </mark>
                  ) : (
                    <span key={k}>{seg.text}</span>
                  ),
                )}
              </div>
            )}
            <Textarea
              ref={inputRef}
              data-chat-input
              value={input}
              onChange={(e) => {
                const text = e.target.value;
                const caret = e.target.selectionStart;
                // Mid-composition text is not a step: the whole composition is recorded when it ends.
                if ((e.nativeEvent as InputEvent).isComposing || composeBase.current) setInput(text);
                else {
                  // A paste or drop is a step of its own; keystrokes join while typing goes on.
                  const typed = !/^insertFrom/.test((e.nativeEvent as InputEvent).inputType ?? "");
                  changeInput(text, caret, typed ? "type" : "edit", { text: input, caret: Math.max(0, caret - (text.length - input.length)) });
                }
                syncMention(text, caret);
              }}
              onCompositionStart={() => {
                composeBase.current = snapNow();
              }}
              onCompositionEnd={(e) => {
                const base = composeBase.current;
                composeBase.current = null;
                if (base) history.current.record(base, { text: e.currentTarget.value, caret: e.currentTarget.selectionStart }, "type");
              }}
              onSelect={(e) => syncMention(e.currentTarget.value, e.currentTarget.selectionStart)}
              onBlur={() => setMention(null)}
              onDragOver={(e) => {
                if (!e.dataTransfer.types.includes(DOC_DRAG_TYPE)) return;
                e.preventDefault();
                e.stopPropagation();
              }}
              onDrop={(e) => {
                const doc = docs.find((d) => d.id === e.dataTransfer.getData(DOC_DRAG_TYPE));
                if (!doc) return;
                e.preventDefault();
                e.stopPropagation();
                mentionAtCaret(doc);
              }}
              onKeyDown={onKeyDown}
              onClick={(e) => {
                const el = e.currentTarget;
                if (el.selectionStart !== el.selectionEnd) return;
                const token = tokenAt(el.value, el.selectionStart, inputTokens);
                const file = token && fileRefs.find((r) => r.token === token);
                const range = file && tokenRangeAt(el.value, el.selectionStart, inputTokens);
                if (file && range) {
                  // A file token: the picker, to put another file in its place (the caret stays where clicked).
                  const rows = groupDocs(docs, "", activeId);
                  const index = Math.max(0, rows.slice(0, 80).findIndex((r) => r.doc.id === file.doc.id));
                  setMention({ start: range[0], query: "", index, replace: range });
                  return;
                }
                const sel = token && pinned.find((p) => p.token === token);
                if (!sel) return;
                // The caret never rests inside a token: put it after the one clicked.
                const end = tokenStep(el.value, inputTokens, el.selectionStart, 1);
                if (end !== undefined) el.setSelectionRange(end, end);
                onRevealSelection(sel);
              }}
              onScroll={(e) => {
                if (backdropRef.current) backdropRef.current.scrollTop = e.currentTarget.scrollTop;
              }}
              spellCheck={false}
              placeholder="输入消息，Enter 发送，Shift+Enter 换行"
              disabled={resuming}
              rows={1}
              className="relative max-h-40 min-h-9 resize-none border-0 bg-transparent shadow-none [scrollbar-gutter:stable] focus-visible:ring-0 dark:bg-transparent"
            />
          </div>
          {turnOpen ? (
            <Button type="button" size="icon" variant="secondary" onClick={cancelTurn} aria-label="停止" title="停止（Esc）">
              <Square className="size-3.5 fill-current" />
            </Button>
          ) : (
            <Button type="submit" size="icon" disabled={stuck || resuming || !input.trim()}>
              <Send />
            </Button>
          )}
        </div>
      </form>
    </section>
  );
}

/** The group's earlier conversations, to reopen one. */
function HistoryMenu({
  groupKey,
  current,
  onSelect,
  onDelete,
}: {
  groupKey: string;
  current?: string;
  onSelect: (sessionId: string) => void;
  onDelete: (sessionId: string) => void;
}) {
  const [list, setList] = useState<SessionEntry[]>([]);
  const [open, setOpen] = useState(false);
  const toggle = (next: boolean) => {
    if (next) setList(listGroupSessions(groupKey).list);
    setOpen(next);
  };
  // The 对话 menu's 历史对话…; the latest groupKey through a ref, so the listener subscribes once.
  const toggleRef = useRef(toggle);
  toggleRef.current = toggle;
  useEffect(() => bridge?.onMenuCommand((cmd) => cmd === "history" && toggleRef.current(true)), []);
  return (
    <DropdownMenu.Root open={open} onOpenChange={toggle}>
      <Tooltip>
        <TooltipTrigger asChild>
          <DropdownMenu.Trigger asChild>
            <Button variant="ghost" size="icon-sm" aria-label="历史对话">
              <MessagesSquare />
            </Button>
          </DropdownMenu.Trigger>
        </TooltipTrigger>
        <TooltipContent>历史对话</TooltipContent>
      </Tooltip>
      <DropdownMenu.Portal>
        <DropdownMenu.Content
          align="end"
          sideOffset={4}
          className="z-50 max-h-[60vh] w-72 overflow-y-auto rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md"
        >
          {list.length === 0 ? (
            <div className="px-2 py-1.5 text-muted-foreground">还没有历史对话</div>
          ) : (
            list.map((e) => (
              <DropdownMenu.Item
                key={e.sessionId}
                onSelect={() => e.sessionId !== current && onSelect(e.sessionId)}
                className="group flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none select-none data-[highlighted]:bg-accent"
              >
                <div className="min-w-0 flex-1">
                  <div className="truncate">{e.title ?? "未命名对话"}</div>
                  <div className="text-[11px] text-muted-foreground">{formatTime(e.updatedAt)}</div>
                </div>
                {e.sessionId === current && <Check className="size-4 shrink-0 text-muted-foreground" />}
                <button
                  type="button"
                  aria-label="删除对话"
                  title="删除对话"
                  className="shrink-0 rounded p-0.5 text-muted-foreground opacity-0 group-hover:opacity-100 group-data-[highlighted]:opacity-100 hover:bg-destructive/10 hover:text-destructive focus-visible:opacity-100"
                  onClick={(ev) => {
                    // not a selection of the conversation
                    ev.preventDefault();
                    ev.stopPropagation();
                    if (!window.confirm(`删除对话「${e.title ?? "未命名对话"}」？删除后不能在历史对话中找回，AI 已经做的修改和保存的文档不受影响。`)) return;
                    onDelete(e.sessionId);
                    setList(listGroupSessions(groupKey).list);
                  }}
                >
                  <Trash2 className="size-3.5" />
                </button>
              </DropdownMenu.Item>
            ))
          )}
        </DropdownMenu.Content>
      </DropdownMenu.Portal>
    </DropdownMenu.Root>
  );
}

function formatTime(ms: number): string {
  const d = new Date(ms);
  const now = new Date();
  const hm = d.toLocaleTimeString("zh-CN", { hour: "2-digit", minute: "2-digit" });
  if (d.toDateString() === now.toDateString()) return `今天 ${hm}`;
  return `${d.getMonth() + 1}月${d.getDate()}日 ${hm}`;
}

/**
 * One message. eve keeps the message objects of turns that didn't change, so memo skips every
 * message but the streaming one.
 */
const ChatMessage = memo(function ChatMessage({ message }: { message: EveMessage }) {
  return (
    <article
      className={cn(
        "flex flex-col gap-2 text-sm",
        message.role === "user"
          ? "max-w-[85%] self-end rounded-2xl rounded-br-sm bg-primary px-4 py-2.5 text-primary-foreground transition-opacity"
          : "w-full self-start",
        // not yet received by the server
        message.role === "user" && message.metadata?.status === "submitted" && "opacity-70",
      )}
    >
      {message.parts.map((part, index) => (
        <MessagePart key={"id" in part && part.id ? part.id : "callId" in part ? part.callId : index} part={part} role={message.role} />
      ))}
    </article>
  );
});

/** The model is busy (the gateway's 429 / 503 after trying its upstreams). */
const MODEL_BUSY = /模型使用人数较多|访问量过大|模型繁忙|暂时没有可用|服务暂时不可用/;
/** The Owlpin account is out of credits (the gateway answers 402 insufficient_quota). */
const NO_CREDITS = /insufficient_quota|Insufficient credits|积分不足/i;

/**
 * Owlpin Gateway answers in English (OpenAI format); the common cases get a Chinese message. Matched on the
 * message the AI SDK surfaces (it carries the gateway's `error.message`).
 */
const GATEWAY_MESSAGES: [RegExp, string][] = [
  [/Insufficient credits|insufficient_quota/i, "积分不足，请充值后再试。"],
  [/spending limit you set for this app/i, "已达到你给 Doc Studio 设置的积分上限，可以在 Owlpin 控制台「已授权应用」里调整。"],
  [/Too many requests, please slow down/i, "请求太频繁，请稍后再试。"],
  [/The model is busy right now/i, "模型繁忙，请稍后再试。"],
  [/No upstream is available|No default model is configured|Service temporarily unavailable/i, "模型服务暂时不可用，请稍后再试。"],
  [/The upstream model service failed/i, "模型服务出错了，请重试。"],
  [/exceeds the model's context window/i, "这次的内容太长，超出了模型能处理的长度。可以新开对话，或只选中需要的部分再试。"],
  [/Invalid or expired access token|Missing bearer token/i, "Owlpin Gateway 账号登录已失效，请在「设置」中重新登录。"],
];

/**
 * Model errors arrive wrapped by the AI SDK's retries ("AI_RetryError: Failed after 3 attempts. Last error:
 * AI_APICallError: <message>"); show only the backend's message.
 */
/** eve refuses messages to a conversation the server no longer runs (stranded, or dormant after a dev restart). */
const INACTIVE_SESSION = /no longer active|not resumed|SessionStranded|DevelopmentRunUnavailable/i;

function readableError(message: string): string {
  const last = message.split(/AI_APICallError:\s*/).pop()?.trim() || message;
  return GATEWAY_MESSAGES.find(([re]) => re.test(last))?.[1] ?? last;
}
