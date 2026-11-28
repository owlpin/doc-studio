import { activeTurn } from "eve/events";
import { type EveMessage, useEveAgent } from "eve/react";
import { AtSign, Check, History, MessageSquarePlus, Send, Square, Trash2, X } from "lucide-react";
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
import { isMac, MOD } from "@/lib/keys";
import { BLANK_PROMPTS } from "@/lib/blank";
import { bridge, type DocMeta } from "@/lib/bridge";
import { DOC_DRAG_TYPE, filterDocs, insertMention, type MentionRef, mentionQuery, resolveMentions, startMention } from "@/lib/mentions";
import { type Activity, activityOf, busyElsewhere, cachedEvents, cacheEvents, type Watched } from "@/lib/background-sessions";
import { listGroupSessions, loadGroupSession, saveGroupSession, type SessionEntry, sessionGone, titleGroupSession } from "@/lib/saved-session";
import { pendingIndicator } from "@/lib/turn-activity";
import { cn } from "@/lib/utils";
import { CREDIT_SHOP_URL } from "../../../electron/links";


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

/** Tools whose output `docId` is a document the agent just edited (opened so the user sees the review). */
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

/** The selection in the preview, as the agent gets it and as the chip above the input shows it. */
export type ChatSelection = {
  /** What the agent gets as `selection`. */
  ref: string;
  label: string;
  /** Full selected text (Word), shown on hover. */
  title?: string;
  word: boolean;
};

export type ChatPanelHandle = {
  /** Put the caret in the chat box (optionally with `text`). */
  focus: (text?: string) => void;
};

type Props = {
  /** The document group the conversation belongs to (`rootId`, or the general group). */
  groupKey: string;
  /** The group's original document, named in the title bar (none for the general group). */
  groupDoc?: DocMeta;
  docs: DocMeta[];
  activeDoc?: DocMeta;
  activeBlank: boolean;
  selection: ChatSelection | null;
  onClearSelection: () => void;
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
  /** The free model is in use: it runs one task at a time. */
  freeModel: boolean;
  /** Conversations followed in the background (not this one). */
  background: readonly Watched[];
  groupName: (groupKey: string) => string;
  /** 「查看该对话」: show a conversation that is still working. */
  onShowConversation: (target: { sessionId: string; groupKey: string }) => void;
  /** The model was switched from here (to a paid one). */
  onModelChanged: () => void;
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
  activeBlank,
  selection,
  onClearSelection,
  needsModel,
  onOpenSettings,
  onOpenDoc,
  takePendingFocus,
  onSwitchSession,
  onDeleteSession,
  onLeave,
  freeModel,
  background,
  groupName,
  onShowConversation,
  onModelChanged,
  ref,
}: Props) {
  // The agent learns which document the user is looking at through clientContext on every turn.
  const ctxRef = useRef({ activeDoc, docs, selection, activeBlank, groupDoc });
  ctxRef.current = { activeDoc, docs, selection, activeBlank, groupDoc };
  /** Documents the message being sent refers to with `@文件名`. */
  const refsRef = useRef<MentionRef[]>([]);

  const [savedSession] = useState(() => loadGroupSession(groupKey));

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
      saveGroupSession(groupKey, s);
      if (s && titleRef.current) {
        titleGroupSession(groupKey, s.sessionId, titleRef.current);
        titleRef.current = null;
      }
    },
    prepareSend: (input) => {
      const { activeDoc: a, docs: all, selection: sel, activeBlank: blank, groupDoc: g } = ctxRef.current;
      return {
        ...input,
        clientContext: {
          activeDoc: a ? { docId: a.id, name: a.name, format: a.format, ...(blank ? { blank: true } : {}) } : null,
          ...(g ? { sessionDoc: { docId: g.id, name: g.name } } : {}),
          selection: sel?.ref ?? null,
          ...(refsRef.current.length ? { refs: refsRef.current } : {}),
          docs: all.slice(-20).map((d) => ({ docId: d.id, name: d.name, format: d.format })),
        },
      };
    },
  });
  // Recording the website demo (scripts/demo/record.mjs, hash "demo-record"): expose the conversation to the recorder.
  useEffect(() => {
    if (location.hash.includes("demo-record")) (window as unknown as { __demoMessages: unknown }).__demoMessages = agent.messages;
  }, [agent.messages]);

  const [input, setInput] = useState("");
  const inputRef = useRef<HTMLTextAreaElement>(null);
  // `@` references: which document each inserted name meant, and the picker while typing one.
  const picked = useRef(new Map<string, string>());
  const [mention, setMention] = useState<{ start: number; query: string; index: number } | null>(null);
  const activeId = activeDoc?.id ?? null;
  const mentionDocs = useMemo(
    () => (mention ? filterDocs(docs, mention.query, activeId).slice(0, 50) : []),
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
    if (text !== undefined) setInput(text);
    requestAnimationFrame(() => {
      const el = inputRef.current;
      el?.focus();
      if (text !== undefined) el?.setSelectionRange(text.length, text.length);
    });
  }
  useImperativeHandle(ref, () => ({ focus }));
  useEffect(() => {
    const pending = takePendingFocus();
    if (pending !== null) focus(pending);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  /** Open, update or close the picker for the text and caret. */
  function syncMention(text: string, caret: number) {
    const q = mentionQuery(text, caret);
    setMention((m) => (q ? { ...q, index: m && m.start === q.start && m.query === q.query ? m.index : 0 } : null));
  }

  /** Replace the `@query` starting at `start` (up to the caret) with a reference to `doc`. */
  function pickMention(doc: DocMeta, start = mention?.start) {
    if (start === undefined) return;
    const caret = inputRef.current?.selectionStart ?? input.length;
    const next = insertMention(input, start, Math.max(caret, start + 1), doc.name);
    picked.current.set(doc.name, doc.id);
    setInput(next.text);
    setMention(null);
    setCaret(next.caret);
  }

  /** Insert a reference at the caret (the "@" button / a document dropped on the input). */
  function mentionAtCaret(doc?: DocMeta) {
    const caret = inputRef.current?.selectionStart ?? input.length;
    const at = startMention(input, caret);
    if (!doc) {
      setInput(at.text);
      setMention({ start: at.caret - 1, query: "", index: 0 });
      setCaret(at.caret);
      return;
    }
    const next = insertMention(at.text, at.caret - 1, at.caret, doc.name);
    picked.current.set(doc.name, doc.id);
    setInput(next.text);
    setMention(null);
    setCaret(next.caret);
  }

  async function importAndMention() {
    const start = mention?.start;
    setMention(null);
    const imported = (await bridge?.importDialog()) ?? [];
    const doc = imported.at(-1);
    if (doc && start !== undefined) pickMention(doc, start);
    else setCaret(inputRef.current?.selectionStart ?? input.length);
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
      saveGroupSession(groupKey, undefined);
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
      // still catching up: unknown, so follow it in the background to find out
      activity: a.status === "resuming" ? "busy" : activityOf(a),
    });
  }
  // eslint-disable-next-line react-hooks/exhaustive-deps
  useEffect(() => () => leave(), []);

  /** The free model runs one task at a time: another conversation still working blocks sending here. */
  const blocker = freeModel ? busyElsewhere(background, agent.session?.sessionId) : undefined;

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
        // New documents, and documents whose draft the agent just edited (so the user sees the review).
        const produced = (out?.newDocId ?? (EDITING_TOOLS.has(p.name) ? out?.docId : undefined)) as string | undefined;
        if (produced) onOpenDoc(produced, sessionIdRef.current);
      }
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [agent.messages, resuming]);

  const [switchingToPaid, setSwitchingToPaid] = useState(false);
  const [switchNotice, setSwitchNotice] = useState<string | null>(null);
  /** The free model is busy: switch the Owlpin account to its first paid model, or open Settings when there is none. */
  async function switchToPaid() {
    if (!bridge) return;
    setSwitchingToPaid(true);
    try {
      const paid = (await bridge.owlpin.models()).find((m) => !m.free);
      if (!paid) {
        onOpenSettings();
        return;
      }
      await bridge.setActive("owlpin", paid.id);
      onModelChanged();
      setSwitchNotice(`已切换到付费模型 ${paid.name}（按用量扣 Doc Studio 积分），重新发送消息即可`);
    } catch {
      onOpenSettings();
    } finally {
      setSwitchingToPaid(false);
    }
  }

  /** A message to send again once the new conversation (started for it) is ready. */
  const [resend, setResend] = useState<string | null>(null);
  const inactive = agent.error ? INACTIVE_SESSION.test(agent.error.message) : false;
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
    submit(t);
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [resend, agent.session, agent.messages.length, resuming]);

  function submit(text = input) {
    setSwitchNotice(null);
    const t = text.trim();
    if (!t || resuming || blocker || stuck) return;
    if (agent.messages.length === 0) titleRef.current = t;
    refsRef.current = resolveMentions(t, docs, picked.current);
    picked.current = new Map();
    setMention(null);
    setInput("");
    // A refused send also shows up as agent.error (rendered below): only keep it out of the console.
    agent.send(t).catch((error: unknown) => console.warn("[doc-studio] sending failed", error));
  }

  function onKeyDown(event: KeyboardEvent<HTMLTextAreaElement>) {
    if (mention && !event.nativeEvent.isComposing) {
      const count = mentionDocs.length + 1; // + "从电脑选择文件…"
      const move = (d: number) => setMention({ ...mention, index: (mention.index + d + count) % count });
      if (event.key === "ArrowDown" || event.key === "ArrowUp") {
        event.preventDefault();
        return move(event.key === "ArrowDown" ? 1 : -1);
      }
      if (event.key === "Enter" || event.key === "Tab") {
        event.preventDefault();
        const doc = mentionDocs[mention.index];
        return doc ? pickMention(doc) : void importAndMention();
      }
      if (event.key === "Escape") {
        event.preventDefault();
        return setMention(null);
      }
    }
    if (event.key === "Escape" && turnOpen && !event.nativeEvent.isComposing) {
      event.preventDefault();
      return cancelTurn();
    }
    if (event.key === "Enter" && !event.shiftKey && !event.nativeEvent.isComposing) {
      // ⌘↩ in an empty box accepts the AI's proposed changes (handled by the preview panel).
      if ((event.metaKey || event.ctrlKey) && !input.trim()) return;
      event.preventDefault();
      submit();
    }
  }

  const quickActions = selection?.word ? WORD_QUICK_ACTIONS : QUICK_ACTIONS;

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
                <div className="font-medium">登录云鸮小助账号，开始使用</div>
                <div className="text-xs text-muted-foreground">在浏览器中登录，新用户可直接注册。也可以登录 WorkBuddy / 千问办公订阅。</div>
              </div>
              <Button size="sm" className="shrink-0" onClick={onOpenSettings}>
                去登录
              </Button>
            </div>
          )}
          {agent.messages.length === 0 && !resuming && (
            <div className={cn("flex flex-col items-center gap-4 text-center", needsModel ? "mt-[12vh]" : "mt-[18vh]")}>
              <div className="text-lg font-semibold">今天想处理哪个文档？</div>
              <p className="flex max-w-full min-w-0 text-sm text-muted-foreground">
                {activeDoc ? (
                  <>
                    <span className="shrink-0">当前文档：</span>
                    <span className="truncate" title={activeDoc.name}>
                      {activeDoc.name}
                    </span>
                  </>
                ) : (
                  "先在左侧新建，或导入、拖入一个 Excel / CSV / Word 文件。"
                )}
              </p>
              <div className="flex max-w-xl flex-wrap justify-center gap-2">
                {(activeBlank && (activeDoc?.format === "word" || activeDoc?.format === "excel")
                  ? BLANK_PROMPTS[activeDoc.format]
                  : activeDoc?.format === "word"
                    ? WORD_SUGGESTIONS
                    : SUGGESTIONS
                ).map((s) => (
                  <Button key={s} variant="outline" size="sm" className="font-normal" disabled={!activeDoc} onClick={() => submit(s)}>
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
              <div className="min-w-0 flex-1">这个对话的后台任务已经中断（应用重启时还没完成），无法继续，也无法停止。已经写入草稿的修改不受影响。</div>
              <Button size="sm" className="shrink-0" onClick={startNewSession}>
                开始新会话
              </Button>
            </div>
          )}
          {agent.error && inactive && (
            <div className="flex items-center gap-3 rounded-md border border-destructive/40 bg-destructive/5 px-3 py-2 text-sm">
              <div className="min-w-0 flex-1 text-destructive">这个对话已经结束（后台服务重启过），不能再发消息了。已经写入草稿或保存的文档不受影响。</div>
              <Button size="sm" className="shrink-0" onClick={resendInNewSession}>
                在新会话中重新发送
              </Button>
            </div>
          )}
          {agent.error && !inactive && (
            <div className="rounded-md border border-destructive/40 bg-destructive/5 px-3 py-2 text-sm text-destructive">
              {readableError(agent.error.message)}
              {FREE_MODEL_BUSY.test(agent.error.message) && (
                <>
                  <span className="ml-1">可以稍后再试，或改用付费模型（消耗 Doc Studio 积分）。</span>
                  <button type="button" className="ml-2 underline disabled:opacity-50" disabled={switchingToPaid} onClick={() => void switchToPaid()}>
                    {switchingToPaid ? "切换中…" : "切换到付费模型"}
                  </button>
                </>
              )}
              {/积分|402|INSUFFICIENT_NEURONS/i.test(agent.error.message) && (
                <>
                  <span className="ml-1">可以购买积分后在 设置 → 积分 里兑换，或切回免费模型。</span>
                  <a href={CREDIT_SHOP_URL} target="_blank" rel="noreferrer" className="ml-2 underline">
                    购买积分
                  </a>
                </>
              )}
              {/API_KEY|API Key|model connection|login|尚未配置模型|尚未登录|已过期|已失效|请先登录|Base URL|401|402|403|积分|没有这个模型/i.test(
                agent.error.message,
              ) && (
                <button type="button" className="ml-2 underline" onClick={onOpenSettings}>
                  去设置
                </button>
              )}
            </div>
          )}
          {switchNotice && (
            <div className="rounded-md border border-emerald-500/40 px-3 py-2 text-sm text-emerald-700 dark:text-emerald-400">
              {switchNotice}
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
        {selection && (
          <div className="mb-1.5 flex flex-wrap gap-1.5">
            {quickActions.map((q) => (
              <Button
                key={q.label}
                type="button"
                variant="outline"
                size="xs"
                className="h-6 rounded-full px-2.5 text-xs font-normal"
                disabled={resuming || Boolean(blocker)}
                onClick={() => submit(q.prompt)}
              >
                {q.label}
              </Button>
            ))}
          </div>
        )}
        {blocker && (
          <div className="mb-2 rounded-md border border-amber-500/40 bg-amber-500/5 px-3 py-2 text-sm text-amber-800 dark:text-amber-300">
            免费模型同时只能处理一个任务，「{groupName(blocker.groupKey)}」的对话还在处理中，完成后再发送。
            <span className="mt-1 flex gap-3">
              <button type="button" className="underline" onClick={() => onShowConversation(blocker)}>
                查看该对话
              </button>
              <button type="button" className="underline disabled:opacity-50" disabled={switchingToPaid} onClick={() => void switchToPaid()}>
                {switchingToPaid ? "切换中…" : "切换到付费模型"}
              </button>
            </span>
          </div>
        )}
        {activeDoc && (
          <div className="mb-1.5 flex min-w-0 items-center gap-1 text-xs text-muted-foreground">
            <span className="shrink-0">上下文：</span>
            <span className="truncate font-medium text-foreground" title={activeDoc.name}>
              {activeDoc.name}
            </span>
            {selection && (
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
        <div className="relative flex items-end gap-1 rounded-xl border bg-card p-2 shadow-xs focus-within:ring-[3px] focus-within:ring-ring/30">
          {mention && (
            <MentionPicker
              docs={mentionDocs}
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
                <AtSign />
              </Button>
            </TooltipTrigger>
            <TooltipContent>引用文件（也可输入 @ 或把左侧文档拖进来）</TooltipContent>
          </Tooltip>
          <Textarea
            ref={inputRef}
            data-chat-input
            value={input}
            onChange={(e) => {
              setInput(e.target.value);
              syncMention(e.target.value, e.target.selectionStart);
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
            placeholder="输入消息，Enter 发送，Shift+Enter 换行"
            disabled={resuming}
            rows={1}
            className="max-h-40 min-h-9 resize-none border-0 bg-transparent shadow-none focus-visible:ring-0 dark:bg-transparent"
          />
          {turnOpen ? (
            <Button type="button" size="icon" variant="secondary" onClick={cancelTurn} aria-label="停止" title="停止（Esc）">
              <Square className="size-3.5 fill-current" />
            </Button>
          ) : (
            <Button type="submit" size="icon" disabled={stuck || resuming || !input.trim() || Boolean(blocker)}>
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
              <History />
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
                    if (!window.confirm(`删除对话「${e.title ?? "未命名对话"}」？删除后不能在历史对话中找回，已写入草稿或保存的文档不受影响。`)) return;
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

/** The Owlpin free model was rate limited (Zhipu 1305) even after the server's retries. */
const FREE_MODEL_BUSY = /免费模型使用人数较多|访问量过大/;

/**
 * Model errors arrive wrapped by the AI SDK's retries ("AI_RetryError: Failed after 3 attempts. Last error:
 * AI_APICallError: <message>"); show only the backend's message.
 */
/** eve refuses messages to a conversation the server no longer runs (stranded, or dormant after a dev restart). */
const INACTIVE_SESSION = /no longer active|not resumed|SessionStranded|DevelopmentRunUnavailable/i;

function readableError(message: string): string {
  const last = message.split(/AI_APICallError:\s*/).pop()?.trim();
  return last || message;
}
