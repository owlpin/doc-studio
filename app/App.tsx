import { activeTurn } from "eve/events";
import { type EveMessage, useEveAgent } from "eve/react";
import { useDefaultLayout } from "react-resizable-panels";
import { AtSign, FileUp, MessageSquarePlus, Send, Square, X } from "lucide-react";
import {
  memo,
  useCallback,
  useEffect,
  useMemo,
  useRef,
  useState,
  type DragEvent,
  type FormEvent,
  type KeyboardEvent,
} from "react";
import { MentionPicker } from "@/components/chat/MentionPicker";
import { MessagePart } from "@/components/chat/MessagePart";
import { PendingInteractions } from "@/components/chat/PendingInteractions";
import { DocumentPanel } from "@/components/docs/DocumentPanel";
import { type CompareRequest, PreviewPanel, type PreviewSelection } from "@/components/preview/PreviewPanel";
import { rangeLabel } from "@/components/preview/rangeLabel";
import { SettingsDialog } from "@/components/SettingsDialog";
import { Badge } from "@/components/ui/badge";
import { Button } from "@/components/ui/button";
import {
  ResizableHandle,
  ResizablePanel,
  ResizablePanelGroup,
} from "@/components/ui/resizable";
import { Textarea } from "@/components/ui/textarea";
import {
  Tooltip,
  TooltipContent,
  TooltipTrigger,
} from "@/components/ui/tooltip";
import { DocActionsContext, type DocActions } from "@/hooks/useDocActions";
import { useDocs } from "@/hooks/useDocs";
import { BLANK_PROMPTS, isBlankDoc } from "@/lib/blank";
import { bridge, type DocMeta } from "@/lib/bridge";
import { type BlankKind, NewDocDialog } from "@/components/docs/NewDocDialog";
import { DOC_DRAG_TYPE, filterDocs, insertMention, type MentionRef, mentionQuery, resolveMentions, startMention } from "@/lib/mentions";
import { loadSession, saveSession, sessionGone } from "@/lib/saved-session";
import { cn } from "@/lib/utils";

const isMac = bridge ? bridge.platform === "darwin" : /mac/i.test(navigator.platform);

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

/** Sheet name as written in a reference: quoted when it has spaces or punctuation. */
function sheetRef(name: string) {
  return /^[\p{L}\p{N}_]+$/u.test(name) ? name : `'${name.replace(/'/g, "''")}'`;
}

export function App() {
  const { docs, drafts, refresh: refreshDocs } = useDocs();
  // `#doc=<id>` deep link (also used by the smoke test) selects a document on launch.
  const [activeId, setActiveId] = useState<string | null>(
    () => /doc=(d_[a-z0-9]+)/.exec(location.hash)?.[1] ?? null,
  );
  const [notice, setNotice] = useState<string | null>(null);
  const [dragging, setDragging] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(() =>
    location.hash.includes("settings"),
  );
  /** No model is usable yet (nothing signed in, or the sign-in lapsed): prompt to sign in. */
  const [needsModel, setNeedsModel] = useState(false);
  useEffect(() => {
    if (settingsOpen || !bridge) return;
    let cancelled = false;
    bridge
      .getSettings()
      // By sign-in state, not by whether a model resolved: a signed-in user offline is not asked to sign in.
      .then((v) => !cancelled && setNeedsModel(!(v.owlpin.signedIn && !v.owlpin.expired) && !v.subscriptions.some((s) => s.signedIn)))
      .catch(() => {});
    return () => {
      cancelled = true;
    };
  }, [settingsOpen]);
  const activeDoc = docs.find((d) => d.id === activeId);
  const [compareRequest, setCompareRequest] = useState<CompareRequest | null>(null);
  const activeBlank = isBlankDoc(activeDoc, activeDoc ? drafts[activeDoc.id] : null);
  const [newKind, setNewKind] = useState<BlankKind | null>(null);
  const [selection, setSelection] = useState<PreviewSelection | null>(null);
  const current = selection && selection.docId === activeId ? selection : null;
  /** What the agent gets as `selection`, and the chip shown above the input. */
  const selectionRef = !current
    ? null
    : "word" in current
      ? `${current.word.from === current.word.to ? current.word.from : `${current.word.from}–${current.word.to}`}：「${clip(current.word.text, 2000)}」`
      : `${sheetRef(current.sheet)}!${rangeLabel(current.sel)}`;
  const selectionLabel = !current
    ? null
    : "word" in current
      ? `${current.word.from === current.word.to ? current.word.from : `${current.word.from}–${current.word.to}`} 「${clip(current.word.text, 16)}」`
      : selectionRef;
  const quickActions = current && "word" in current ? WORD_QUICK_ACTIONS : QUICK_ACTIONS;

  // A tool can open a document before the workspace watcher has refreshed the list. Refresh
  // once and show "opening" meanwhile instead of flashing the empty state.
  const [missingChecked, setMissingChecked] = useState<string | null>(null);
  useEffect(() => {
    if (!activeId || activeDoc || missingChecked === activeId) return;
    let cancelled = false;
    void refreshDocs().finally(() => !cancelled && setMissingChecked(activeId));
    return () => {
      cancelled = true;
    };
  }, [activeId, activeDoc, missingChecked, refreshDocs]);
  const opening = Boolean(activeId && !activeDoc && missingChecked !== activeId);

  const { defaultLayout, onLayoutChanged } = useDefaultLayout({
    id: "doc-studio-main",
    // Documents | chat | preview (the layout saved before the document list was resizable is ignored).
    panelIds: ["docs", "chat", "preview"],
    storage: localStorage,
  });
  const layout = { defaultLayout, onLayoutChanged };

  // App menu → 设置… (⌘, / Ctrl+,)
  useEffect(() => bridge?.onOpenSettings(() => setSettingsOpen(true)), []);

  // The agent learns which document the user is looking at through clientContext on every turn.
  const ctxRef = useRef({ activeDoc, docs, selectionRef, activeBlank });
  ctxRef.current = { activeDoc, docs, selectionRef, activeBlank };
  /** Documents the message being sent refers to with `@文件名`. */
  const refsRef = useRef<MentionRef[]>([]);

  // The conversation survives restarts: the session cursor is saved locally and, on launch,
  // eve replays the session from the server.
  const [savedSession] = useState(loadSession);

  // Same-origin in both modes: Vite proxies /eve/v1 in dev, the app:// protocol in production.
  const agent = useEveAgent({
    initialSession: savedSession,
    resume: Boolean(savedSession),
    onSessionChange: saveSession,
    prepareSend: (input) => {
      const { activeDoc: a, docs: all, selectionRef: sel, activeBlank: blank } = ctxRef.current;
      return {
        ...input,
        clientContext: {
          activeDoc: a ? { docId: a.id, name: a.name, format: a.format, ...(blank ? { blank: true } : {}) } : null,
          selection: sel,
          ...(refsRef.current.length ? { refs: refsRef.current } : {}),
          docs: all
            .slice(-20)
            .map((d) => ({ docId: d.id, name: d.name, format: d.format })),
        },
      };
    },
  });

  const [input, setInput] = useState("");
  const inputRef = useRef<HTMLTextAreaElement>(null);
  // `@` references: which document each inserted name meant, and the picker while typing one.
  const picked = useRef(new Map<string, string>());
  const [mention, setMention] = useState<{ start: number; query: string; index: number } | null>(null);
  const mentionDocs = useMemo(
    () => (mention ? filterDocs(docs, mention.query, activeId).slice(0, 50) : []),
    // eslint-disable-next-line react-hooks/exhaustive-deps
    [mention?.query, docs, activeId],
  );

  /** Open, update or close the picker for the text and caret. */
  function syncMention(text: string, caret: number) {
    const q = mentionQuery(text, caret);
    setMention((m) => (q ? { ...q, index: m && m.start === q.start && m.query === q.query ? m.index : 0 } : null));
  }

  function setCaret(at: number) {
    requestAnimationFrame(() => {
      inputRef.current?.focus();
      inputRef.current?.setSelectionRange(at, at);
    });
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
  const bottomRef = useRef<HTMLDivElement>(null);
  const resuming = agent.status === "resuming";
  // A saved session the server no longer has would stay "resuming": drop it and start afresh.
  const newSessionRef = useRef(agent.newSession);
  newSessionRef.current = agent.newSession;
  useEffect(() => {
    if (!savedSession) return;
    let cancelled = false;
    void sessionGone(savedSession.sessionId).then((gone) => {
      if (!gone || cancelled) return;
      saveSession(undefined);
      newSessionRef.current();
    });
    return () => {
      cancelled = true;
    };
  }, [savedSession]);
  const turnOpen = activeTurn(agent.view) !== undefined;

  // Follow new output only while the user is at the bottom (so scrolling up to read isn't undone
  // on every token), and at most once per frame.
  const stickRef = useRef(true);
  const lastCount = useRef(0);
  useEffect(() => {
    const sent = agent.messages.length > lastCount.current && agent.messages.at(-1)?.role === "user";
    lastCount.current = agent.messages.length;
    if (!stickRef.current && !sent) return;
    const frame = requestAnimationFrame(() => bottomRef.current?.scrollIntoView({ block: "end" }));
    return () => cancelAnimationFrame(frame);
  }, [agent.messages, resuming]);

  // Auto-open documents produced by tools (new versions, workbooks, reports).
  const seenCalls = useRef(new Set<string>());
  useEffect(() => {
    for (const m of agent.messages)
      for (const p of m.parts) {
        if (
          p.type !== "tool" ||
          p.state !== "completed" ||
          seenCalls.current.has(p.callId)
        )
          continue;
        seenCalls.current.add(p.callId);
        // Replayed history (restoring after a restart) must not jump between documents.
        if (resuming) continue;
        const out = p.output as Record<string, unknown> | undefined;
        // New documents, and documents whose draft the agent just edited (so the user sees the review).
        const produced = (out?.newDocId ??
          (p.name === "report_generate" ||
          p.name === "excel_transform" ||
          p.name === "excel_edit" ||
          p.name === "excel_format" ||
          p.name === "excel_sheets" ||
          p.name === "excel_lookup" ||
          p.name === "excel_pivot" ||
          p.name === "recipe_apply" ||
          p.name === "word_edit" ||
          p.name === "word_format"
            ? out?.docId
            : undefined)) as string | undefined;
        if (produced) setActiveId(produced);
      }
  }, [agent.messages]);

  const noticeTimer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const flash = useCallback((msg: string) => {
    setNotice(msg);
    clearTimeout(noticeTimer.current);
    noticeTimer.current = setTimeout(() => setNotice(null), 4000);
  }, []);

  const actions = useMemo<DocActions>(
    () => ({
      openDoc: (id) => setActiveId(id),
      saveDoc: (id, sheet?: string) =>
        void bridge
          ?.saveAs(id, sheet)
          .then((p) => p && flash(`已保存到 ${p}`))
          .catch((e: Error) => flash(e.message)),
      openExternal: (id) =>
        void bridge?.openExternal(id).catch((e: Error) => flash(e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""))),
      docs,
    }),
    [flash, docs],
  );

  // Saves made in Word/Excel/WPS arrive as versions: say so, and follow them from the document that was opened.
  useEffect(() => {
    if (!bridge) return;
    const offImported = bridge.onExternalImported((e) => {
      flash(`${e.updated ? "已更新" : "已从客户端导入修改"}：${e.name}${e.sourceHasDraft ? "（原文档的 AI 草稿仍保留）" : ""}`);
      setActiveId((cur) => (cur === e.sourceId || cur === e.docId ? e.docId : cur));
    });
    const offError = bridge.onExternalError(flash);
    return () => {
      offImported();
      offError();
    };
  }, [flash]);

  /** Put the caret in the chat box (optionally with `text`). */
  const focusChat = useCallback((text?: string) => {
    if (text !== undefined) setInput(text);
    requestAnimationFrame(() => {
      const el = document.querySelector<HTMLTextAreaElement>("textarea[data-chat-input]");
      el?.focus();
      if (text !== undefined) el?.setSelectionRange(text.length, text.length);
    });
  }, []);

  async function createBlank(kind: BlankKind, name: string) {
    if (!bridge) return;
    const meta = await bridge.createBlank(kind, name);
    setNewKind(null);
    await refreshDocs();
    setActiveId(meta.id);
    focusChat();
  }

  // Stable callbacks: the document and preview panels are memoized and must not re-render per token.
  const importDialog = useCallback(async () => {
    const imported = (await bridge?.importDialog()) ?? [];
    if (imported[0]) setActiveId(imported[imported.length - 1]!.id);
  }, []);
  const onImport = useCallback(() => void importDialog(), [importDialog]);
  const openSettings = useCallback(() => setSettingsOpen(true), []);
  const [switchingToPaid, setSwitchingToPaid] = useState(false);
  const [switchNotice, setSwitchNotice] = useState<string | null>(null);
  /** The free model is busy: switch the Owlpin account to its first paid model, or open Settings when there is none. */
  const switchToPaid = useCallback(async () => {
    if (!bridge) return;
    setSwitchingToPaid(true);
    try {
      const paid = (await bridge.owlpin.models()).find((m) => !m.free);
      if (!paid) {
        setSettingsOpen(true);
        return;
      }
      await bridge.setActive("owlpin", paid.id);
      setSwitchNotice(`已切换到付费模型 ${paid.name}（按用量扣 Doc Studio 积分），重新发送消息即可`);
    } catch {
      setSettingsOpen(true);
    } finally {
      setSwitchingToPaid(false);
    }
  }, []);
  const onCompare = useCallback((doc: DocMeta, parentId: string) => {
    setActiveId(doc.id);
    setCompareRequest({ docId: doc.id, leftId: parentId, n: Date.now() });
  }, []);

  async function onDrop(e: DragEvent) {
    e.preventDefault();
    setDragging(false);
    if (!bridge) return;
    const { imported, errors } = await bridge.importFiles([
      ...e.dataTransfer.files,
    ]);
    if (imported.length) setActiveId(imported[imported.length - 1]!.id);
    if (errors.length) flash(errors.join("；"));
  }

  const removeDoc = useCallback(async (doc: DocMeta) => {
    if (
      !bridge ||
      !window.confirm(
        `从工作区移除「${doc.name}」？（不会影响你电脑上的原始文件）`,
      )
    )
      return;
    await bridge.removeDoc(doc.id);
    setActiveId((cur) => (cur === doc.id ? null : cur));
  }, []);
  const onRemove = useCallback((d: DocMeta) => void removeDoc(d), [removeDoc]);

  function submit(text = input) {
    setSwitchNotice(null);
    const t = text.trim();
    if (!t || resuming) return;
    refsRef.current = resolveMentions(t, docs, picked.current);
    picked.current = new Map();
    setMention(null);
    setInput("");
    void agent.send(t);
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
    if (
      event.key === "Enter" &&
      !event.shiftKey &&
      !event.nativeEvent.isComposing
    ) {
      event.preventDefault();
      submit();
    }
  }

  return (
    <DocActionsContext.Provider value={actions}>
      <div
        className="relative flex h-screen flex-col"
        onDragOver={(e) => {
          if (e.dataTransfer.types.includes("Files")) {
            e.preventDefault();
            setDragging(true);
          }
        }}
        onDragLeave={(e) => e.currentTarget === e.target && setDragging(false)}
        onDrop={onDrop}
      >
        {/* Documents | chat | preview, each reaching the window top (its top row is the title bar);
            split by draggable dividers (layout remembered across launches) */}
        <ResizablePanelGroup
          orientation="horizontal"
          id="doc-studio-main"
          className="min-h-0 flex-1"
          {...layout}
        >
            {/* Keeps its pixel width when the window is resized. */}
            <ResizablePanel
              id="docs"
              defaultSize="240px"
              minSize="180px"
              maxSize="480px"
              groupResizeBehavior="preserve-pixel-size"
              className="flex min-w-0"
            >
              <DocumentPanel
                docs={docs}
                drafts={drafts}
                activeId={activeId}
                onSelect={setActiveId}
                onCompare={onCompare}
                onImport={onImport}
                onNew={setNewKind}
                onRemove={onRemove}
                onOpenExternal={actions.openExternal}
                onSettings={openSettings}
              />
            </ResizablePanel>

            <ResizableHandle
              className="transition-colors hover:bg-primary/40 data-[separator=active]:bg-primary/60"
            />

            <ResizablePanel id="chat" minSize={320} className="flex min-w-0">
              <section className="flex min-w-0 flex-1 flex-col">
                {/* Chat title bar (drags the window on macOS, where the OS title bar is hidden) */}
                <div
                  className={cn(
                    "flex h-13 shrink-0 items-center gap-2 px-3",
                    isMac && "[-webkit-app-region:drag]",
                  )}
                >
                  <span className="text-sm font-medium">对话</span>
                  {agent.status !== "idle" && (
                    <Badge
                      variant={agent.status === "busy" ? "default" : "secondary"}
                      className="font-normal"
                    >
                      {STATUS_LABEL[agent.status]}
                    </Badge>
                  )}
                  {!bridge && (
                    <span className="truncate text-xs text-amber-600">
                      浏览器模式：文件功能仅在桌面应用中可用
                    </span>
                  )}
                  <div className="ml-auto [-webkit-app-region:no-drag]">
                    <Tooltip>
                      <TooltipTrigger asChild>
                        <Button
                          variant="ghost"
                          size="icon-sm"
                          aria-label="新会话"
                          onClick={() => {
                            seenCalls.current.clear();
                            agent.newSession();
                          }}
                        >
                          <MessageSquarePlus />
                        </Button>
                      </TooltipTrigger>
                      <TooltipContent>新会话</TooltipContent>
                    </Tooltip>
                  </div>
                </div>
                <div
                  className="min-w-0 flex-1 overflow-x-hidden overflow-y-auto"
                  onScroll={(e) => {
                    const el = e.currentTarget;
                    stickRef.current = el.scrollHeight - el.scrollTop - el.clientHeight < 80;
                  }}
                >
                  <div className="mx-auto flex max-w-3xl min-w-0 flex-col gap-4 px-6 py-6 [overflow-wrap:anywhere]">
                    {agent.messages.length === 0 && needsModel && (
                      <div className="mx-auto mt-6 flex w-full max-w-xl items-center gap-3 rounded-lg border border-primary/30 bg-primary/5 px-4 py-3 text-sm">
                        <div className="min-w-0 flex-1">
                          <div className="font-medium">登录 Owlpin 账号，开始使用</div>
                          <div className="text-xs text-muted-foreground">在浏览器中登录，新用户可直接注册。也可以登录 WorkBuddy / 千问办公订阅。</div>
                        </div>
                        <Button size="sm" className="shrink-0" onClick={() => setSettingsOpen(true)}>
                          去登录
                        </Button>
                      </div>
                    )}
                    {agent.messages.length === 0 && (
                      <div className={cn("flex flex-col items-center gap-4 text-center", needsModel ? "mt-[12vh]" : "mt-[18vh]")}>
                        <div className="text-lg font-semibold">
                          今天想处理哪个文档？
                        </div>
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
                            <Button
                              key={s}
                              variant="outline"
                              size="sm"
                              className="font-normal"
                              disabled={!activeDoc}
                              onClick={() => submit(s)}
                            >
                              {s}
                            </Button>
                          ))}
                        </div>
                      </div>
                    )}
                    {agent.messages.map((message) => (
                      <ChatMessage key={message.id} message={message} />
                    ))}
                    {agent.error && (
                      <div className="rounded-md border border-destructive/40 bg-destructive/5 px-3 py-2 text-sm text-destructive">
                        {readableError(agent.error.message)}
                        {FREE_MODEL_BUSY.test(agent.error.message) && (
                          <>
                            <span className="ml-1">可以稍后再试，或改用付费模型（消耗 Doc Studio 积分）。</span>
                            <button
                              type="button"
                              className="ml-2 underline disabled:opacity-50"
                              disabled={switchingToPaid}
                              onClick={() => void switchToPaid()}
                            >
                              {switchingToPaid ? "切换中…" : "切换到付费模型"}
                            </button>
                          </>
                        )}
                        {/积分|402|INSUFFICIENT_NEURONS/i.test(agent.error.message) && (
                          <span className="ml-1">可以在 设置 → Owlpin 账号 里兑换积分，或切回免费模型。</span>
                        )}
                        {/API_KEY|API Key|model connection|login|尚未配置模型|尚未登录|已过期|已失效|请先登录|Base URL|401|402|403|积分|没有这个模型/i.test(
                          agent.error.message,
                        ) && (
                          <button
                            type="button"
                            className="ml-2 underline"
                            onClick={() => setSettingsOpen(true)}
                          >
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
                    <div ref={bottomRef} />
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
                  {selectionRef && (
                    <div className="mb-1.5 flex flex-wrap gap-1.5">
                      {quickActions.map((q) => (
                        <Button
                          key={q.label}
                          type="button"
                          variant="outline"
                          size="xs"
                          className="h-6 rounded-full px-2.5 text-xs font-normal"
                          disabled={resuming}
                          onClick={() => submit(q.prompt)}
                        >
                          {q.label}
                        </Button>
                      ))}
                    </div>
                  )}
                  {activeDoc && (
                    <div className="mb-1.5 flex min-w-0 items-center gap-1 text-xs text-muted-foreground">
                      <span className="shrink-0">上下文：</span>
                      <span
                        className="truncate font-medium text-foreground"
                        title={activeDoc.name}
                      >
                        {activeDoc.name}
                      </span>
                      {selectionRef && (
                        <span
                          className="flex min-w-0 items-center gap-0.5 rounded bg-primary/10 py-0.5 pr-0.5 pl-1.5 font-mono text-foreground"
                          title={current && "word" in current ? current.word.text : undefined}
                        >
                          <span className="truncate">{selectionLabel}</span>
                          <button
                            type="button"
                            aria-label="不使用选区"
                            className="rounded p-0.5 hover:bg-primary/15"
                            onClick={() => setSelection(null)}
                          >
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
                      <Button
                        type="button"
                        size="icon"
                        variant="secondary"
                        onClick={() => void agent.cancel()}
                      >
                        <Square className="size-3.5 fill-current" />
                      </Button>
                    ) : (
                      <Button
                        type="submit"
                        size="icon"
                        disabled={resuming || !input.trim()}
                      >
                        <Send />
                      </Button>
                    )}
                  </div>
                </form>
              </section>
            </ResizablePanel>

            <ResizableHandle
              className="transition-colors hover:bg-primary/40 data-[separator=active]:bg-primary/60"
            />

            {/* Document preview */}
            <ResizablePanel
              id="preview"
              defaultSize="40"
              minSize={320}
              className="flex min-w-0"
            >
              <aside className="flex min-w-0 flex-1 flex-col">
                <PreviewPanel
                  doc={activeDoc}
                  opening={opening}
                  onSave={actions.saveDoc}
                  onOpenExternal={actions.openExternal}
                  onOpenDoc={setActiveId}
                  onSelectionChange={setSelection}
                  flash={flash}
                  onAskAI={focusChat}
                  blank={activeBlank}
                  docs={docs}
                  compareRequest={compareRequest}
                />
              </aside>
            </ResizablePanel>
        </ResizablePanelGroup>

        {dragging && (
          <div className="pointer-events-none absolute inset-0 z-50 flex items-center justify-center bg-background/80 backdrop-blur-sm">
            <div className="flex flex-col items-center gap-2 rounded-2xl border-2 border-dashed border-primary/50 px-16 py-12 text-sm">
              <FileUp className="size-8" />
              松开以导入 Excel / CSV / Word
            </div>
          </div>
        )}
        {notice && (
          <div className="absolute bottom-6 left-1/2 z-50 -translate-x-1/2 rounded-lg border bg-popover px-4 py-2 text-sm shadow-lg">
            {notice}
          </div>
        )}
        <SettingsDialog open={settingsOpen} onOpenChange={setSettingsOpen} />
        <NewDocDialog kind={newKind} onClose={() => setNewKind(null)} onCreate={createBlank} />
      </div>
    </DocActionsContext.Provider>
  );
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
          ? "max-w-[85%] self-end rounded-2xl rounded-br-sm bg-primary px-4 py-2.5 text-primary-foreground"
          : "w-full self-start",
      )}
    >
      {message.parts.map((part, index) => (
        <MessagePart
          key={"id" in part && part.id ? part.id : "callId" in part ? part.callId : index}
          part={part}
          role={message.role}
        />
      ))}
    </article>
  );
});

function clip(text: string, max: number): string {
  const t = text.replace(/\s+/g, " ");
  return t.length > max ? `${t.slice(0, max)}…` : t;
}

/** The Owlpin free model was rate limited (Zhipu 1305) even after the server's retries. */
const FREE_MODEL_BUSY = /免费模型使用人数较多|访问量过大/;

/**
 * Model errors arrive wrapped by the AI SDK's retries ("AI_RetryError: Failed after 3 attempts. Last error:
 * AI_APICallError: <message>"); show only the backend's message.
 */
function readableError(message: string): string {
  const last = message.split(/AI_APICallError:\s*/).pop()?.trim();
  return last || message;
}
