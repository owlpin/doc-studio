import { useDefaultLayout } from "react-resizable-panels";
import { FileUp } from "lucide-react";
import { useCallback, useEffect, useMemo, useRef, useState, type DragEvent } from "react";
import { ChatPanel, type ChatPanelHandle } from "@/components/chat/ChatPanel";
import { DocumentPanel, type RowActions } from "@/components/docs/DocumentPanel";
import { PreviewPanel, type PreviewSelection } from "@/components/preview/PreviewPanel";
import { SettingsDialog, type SettingsTab } from "@/components/SettingsDialog";
import {
  ResizableHandle,
  ResizablePanel,
  ResizablePanelGroup,
} from "@/components/ui/resizable";
import { DocActionsContext, type DocActions } from "@/hooks/useDocActions";
import { useDocs } from "@/hooks/useDocs";
import { bridge, type DocMeta } from "@/lib/bridge";
import type { FileRef } from "@/lib/mentions";
import { modOnly, openLayer } from "@/lib/keys";
import type { CellRef } from "@/lib/cell-ref";
import { type ContextSelection, type PinnedSelection, pinSelection, toContextSelection, writtenTokens } from "@/lib/selections";
import { type Activity, groupActivity, type Watched, watchSession } from "@/lib/background-sessions";
import { markOnboardingDone, shouldShowOnboarding } from "@/lib/onboarding";
import { Tour } from "@/components/onboarding/Tour";
import { WelcomeDialog } from "@/components/onboarding/WelcomeDialog";
import { bindGroup, dropGroup, GENERAL_GROUP, loadGroupSession, removeGroupSession, selectGroupSession } from "@/lib/saved-session";

const LAST_DOC_KEY = "doc-studio.lastDoc";
function readLastDoc(): string | null {
  try {
    return localStorage.getItem(LAST_DOC_KEY);
  } catch {
    return null;
  }
}
function writeLastDoc(id: string | null) {
  try {
    if (id) localStorage.setItem(LAST_DOC_KEY, id);
    else localStorage.removeItem(LAST_DOC_KEY);
  } catch {
    // a convenience only
  }
}

export function App() {
  const { docs: allDocs, drafts, refresh: refreshDocs, loaded: docsLoaded } = useDocs();
  // Backups kept by "保存" only show up in the preview's version comparison; files referenced from
  // the computer for a chat message (`external`) aren't part of the workspace.
  const docs = useMemo(() => allDocs.filter((d) => !d.backupOf && !d.external), [allDocs]);
  // `#doc=<id>` deep link (also used by the smoke test) selects a document on launch; otherwise
  // the document open when the app was last closed.
  const [restoredId] = useState(() => (/doc=d_/.test(location.hash) ? null : readLastDoc()));
  const [activeId, setActiveId] = useState<string | null>(() => /doc=(d_[a-z0-9]+)/.exec(location.hash)?.[1] ?? restoredId);
  useEffect(() => writeLastDoc(activeId), [activeId]);
  const [notice, setNotice] = useState<string | null>(null);
  const [dragging, setDragging] = useState(false);
  const [settingsOpen, setSettingsOpen] = useState(() =>
    location.hash.includes("settings"),
  );
  /** No model is usable yet (nothing signed in, or the sign-in lapsed): prompt to sign in. */
  const [needsModel, setNeedsModel] = useState(false);
  const modelCheck = useRef(0);
  const refreshModelState = useCallback(() => {
    if (!bridge) return;
    const n = ++modelCheck.current;
    bridge
      .getSettings()
      .then((v) => {
        if (n !== modelCheck.current) return;
        // By sign-in state, not by whether a model resolved: a signed-in user offline is not asked to sign in.
        setNeedsModel(!(v.owlpin.signedIn && !v.owlpin.expired) && !v.subscriptions.some((s) => s.signedIn) && !v.apis.some((a) => a.model));
      })
      .catch(() => {});
  }, []);
  useEffect(() => {
    if (!settingsOpen) refreshModelState();
  }, [settingsOpen, refreshModelState]);
  const activeDoc = docs.find((d) => d.id === activeId);
  const [selection, setSelection] = useState<PreviewSelection | null>(null);
  const current = selection && selection.docId === activeId ? selection : null;
  /** What the agent gets as `selection`, and the chip shown above the input. */
  const chatSelection = useMemo<ContextSelection | null>(
    () => (current && activeDoc ? toContextSelection(current, activeDoc) : null),
    [current, activeDoc],
  );
  /**
   * Selections added to the conversation (from any document): each one's token is written into the chat
   * input at the caret; a message carries those whose token it still contains. Cleared once one is sent.
   */
  const [pinned, setPinned] = useState<PinnedSelection[]>([]);
  const pinnedRef = useRef(pinned);
  pinnedRef.current = pinned;
  const pinCurrent = useCallback(() => {
    if (!chatSelection) return false;
    const next = pinSelection(pinnedRef.current, chatSelection, activeId);
    pinnedRef.current = next.pinned;
    tokens.current.set(next.token, chatSelection);
    setPinned(next.pinned);
    setSelection(null);
    chatRef.current?.insertToken(next.token);
    return true;
  }, [chatSelection, activeId]);
  /** Files from the computer referenced in the input (`[路径]`); here so a draft carried to another group keeps them. */
  const [fileRefs, setFileRefs] = useState<FileRef<DocMeta>[]>([]);
  const clearPinned = useCallback(() => {
    setPinned([]);
    setFileRefs([]);
  }, []);
  /** The chat input rewrote its tokens for the document open now (file names on or off). */
  const retokened = useCallback((next: PinnedSelection[]) => {
    for (const p of next) tokens.current.set(p.token, p);
    pinnedRef.current = next;
    setPinned(next);
  }, []);
  /** Every token written this run: a click on one in a sent message goes back to its selection. */
  const tokens = useRef(writtenTokens);
  /** Go to a selection: open its document, its sheet, and select it again (`n` makes repeats distinct). */
  const [reveal, setReveal] = useState<{ at: PreviewSelection; n: number } | null>(null);
  const revealSelection = useCallback((sel: ContextSelection) => {
    setActiveId(sel.docId);
    setReveal({ at: sel.at, n: Date.now() });
  }, []);
  const revealToken = useCallback(
    (token: string) => {
      const sel = tokens.current.get(token);
      if (sel) revealSelection(sel);
      return Boolean(sel);
    },
    [revealSelection],
  );
  /** A range the assistant mentioned (`销售!D2:D200`): go to it in the spreadsheet shown now. */
  const revealRange = useMemo(
    () =>
      activeId && activeDoc?.format === "excel"
        ? (ref: CellRef) => setReveal({ at: { docId: activeId, sheet: ref.sheet ?? "", sel: ref.sel }, n: Date.now() })
        : undefined,
    [activeId, activeDoc?.format],
  );
  /** The draft left by a chat panel that went away (another document's group): the next panel takes it. */
  const carryDraft = useCallback((text: string) => {
    if (pendingFocus.current === null) pendingFocus.current = text;
  }, []);
  // ⌘L / Ctrl+L adds the current selection to the conversation, wherever the focus is.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key.toLowerCase() !== "l" || !modOnly(e) || e.isComposing || openLayer()) return;
      if (pinCurrent()) e.preventDefault();
    };
    window.addEventListener("keydown", onKey);
    return () => window.removeEventListener("keydown", onKey);
  }, [pinCurrent]);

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
  // The remembered document was removed since: start with none selected.
  useEffect(() => {
    if (activeId && !activeDoc && missingChecked === activeId && activeId === restoredId) setActiveId(null);
  }, [activeId, activeDoc, missingChecked, restoredId]);

  const { defaultLayout, onLayoutChanged } = useDefaultLayout({
    id: "doc-studio-main",
    // Documents | chat | preview (the layout saved before the document list was resizable is ignored).
    panelIds: ["docs", "chat", "preview"],
    storage: localStorage,
  });
  const layout = { defaultLayout, onLayoutChanged };

  // App menu → 设置… (⌘, / Ctrl+,)
  // App menu → 检查更新… opens it on the About page.
  const [settingsTab, setSettingsTab] = useState<SettingsTab>("model");
  useEffect(
    () =>
      bridge?.onOpenSettings((page) => {
        setSettingsTab(page ?? "model");
        setSettingsOpen(true);
      }),
    [],
  );

  // Conversations belong to document groups (an original and its derived versions share a rootId);
  // the chat panel is remounted per group. While the active document is still loading, the previous
  // group stays.
  const [groupKey, setGroupKey] = useState<string | null>(() => (activeId ? null : GENERAL_GROUP));
  /** A document the agent opened from a conversation: its group continues that conversation if it has none. */
  const carryRef = useRef<{ docId: string; sessionId: string } | null>(null);
  useEffect(() => {
    if (opening) return;
    const next = activeDoc ? activeDoc.rootId : GENERAL_GROUP;
    // Used up once its document shows, even in the same group: a derived file made by a conversation
    // that later becomes a file of its own must not take that conversation along.
    const carry = carryRef.current?.docId === activeDoc?.id ? carryRef.current : null;
    if (carry) carryRef.current = null;
    if (next === groupKey) return;
    if (carry) bindGroup(next, carry.sessionId);
    carryRef.current = null;
    setGroupKey(next);
  }, [activeDoc, opening, groupKey]);
  const groupDoc = groupKey && groupKey !== GENERAL_GROUP ? (docs.find((d) => d.id === groupKey) ?? activeDoc) : undefined;

  /** Bumped to remount the panel on another conversation of the same group. */
  const [sessionNonce, setSessionNonce] = useState(0);
  const switchSession = useCallback(
    (sessionId: string) => {
      if (!groupKey) return;
      selectGroupSession(groupKey, sessionId);
      setSessionNonce((n) => n + 1);
    },
    [groupKey],
  );

  // Conversations left while still working are followed in the background, per conversation (a
  // group can have several); the document list shows their state on their group.
  const [watched, setWatched] = useState<Record<string, Watched>>({});
  const stops = useRef(new Map<string, () => void>());
  const setWatchedActivity = useCallback((sessionId: string, groupKey: string, a: Activity | undefined) => {
    setWatched((cur) => {
      if (cur[sessionId]?.activity === a && cur[sessionId]?.groupKey === groupKey) return cur;
      const next = { ...cur };
      if (a) next[sessionId] = { sessionId, groupKey, activity: a };
      else delete next[sessionId];
      return next;
    });
  }, []);
  const stopWatching = useCallback((sessionId: string) => {
    stops.current.get(sessionId)?.();
    stops.current.delete(sessionId);
    setWatched((cur) => {
      if (!cur[sessionId]) return cur;
      const next = { ...cur };
      delete next[sessionId];
      return next;
    });
  }, []);
  const activity = useMemo(() => groupActivity(Object.values(watched)), [watched]);
  /** The conversation on screen (followed by its panel, not in `watched`). */
  const [chatActivity, setChatActivity] = useState<Activity | undefined>();
  // A turn still running may write to the document: hold saves back until it's done. Any
  // conversation, on screen or in the background: one is filed under the group it was left in, yet
  // may be writing to a document of another group (e.g. one it opened with "@").
  const aiBusy = chatActivity === "busy" || Object.values(watched).some((w) => w.activity === "busy");
  /** Which group the panel being unmounted showed (set at render, read in its cleanup). */
  const shownGroup = useRef(groupKey);
  /** Groups whose last document was removed: their panel's cleanup must not start following them again. */
  const droppedGroups = useRef(new Set<string>());
  const isGroupDropped = useCallback((key: string) => droppedGroups.current.has(key), []);
  /**
   * Conversations deleted from a group's history (`groupKey\nsessionId`): never followed again from
   * that group. Per group: the same session may also be another group's (bindGroup), which keeps it.
   */
  const deletedSessions = useRef(new Set<string>());
  /** Followed conversations, for callbacks that must not change identity with them. */
  const watchedRef = useRef(watched);
  watchedRef.current = watched;
  const onLeave = useCallback(
    (left: { sessionId: string; inbox?: string; activity: Activity | undefined }) => {
      const key = shownGroup.current;
      if (!key || !left.activity || droppedGroups.current.has(key) || deletedSessions.current.has(`${key}\n${left.sessionId}`)) return;
      stops.current.get(left.sessionId)?.();
      stops.current.delete(left.sessionId);
      setWatchedActivity(left.sessionId, key, left.activity);
      if (left.activity !== "busy") return; // waiting on the user: nothing changes until they answer
      const stop = watchSession({
        sessionId: left.sessionId,
        ...(left.inbox ? { inbox: left.inbox } : {}),
        onChange: (a) => {
          if (stops.current.get(left.sessionId) !== stop) return;
          setWatchedActivity(left.sessionId, key, a);
          if (a !== "busy") stops.current.delete(left.sessionId);
        },
      });
      stops.current.set(left.sessionId, stop);
    },
    [setWatchedActivity],
  );
  // The conversation on screen is followed by its panel: stop following it here (whichever group it
  // was left in: the agent may have carried it over to this one).
  useEffect(() => {
    shownGroup.current = groupKey;
    if (!groupKey) return;
    const sessionId = loadGroupSession(groupKey)?.sessionId;
    if (sessionId) stopWatching(sessionId);
  }, [groupKey, sessionNonce, stopWatching]);
  useEffect(() => () => stops.current.forEach((stop) => stop()), []);

  /** Delete a conversation from the group's history; deleting the one on screen starts a new one. */
  const deleteSession = useCallback(
    (sessionId: string) => {
      if (!groupKey) return;
      deletedSessions.current.add(`${groupKey}\n${sessionId}`);
      // Followed for another group (it continues there too): that group keeps following it.
      const w = watchedRef.current[sessionId];
      if (!w || w.groupKey === groupKey) stopWatching(sessionId);
      const shown = loadGroupSession(groupKey)?.sessionId === sessionId;
      removeGroupSession(groupKey, sessionId);
      if (shown) setSessionNonce((n) => n + 1);
    },
    [groupKey, stopWatching],
  );


  const openFromChat = useCallback((docId: string, sessionId: string | undefined) => {
    carryRef.current = sessionId ? { docId, sessionId } : null;
    setActiveId(docId);
  }, []);

  const chatRef = useRef<ChatPanelHandle>(null);
  /** Text for the chat box asked for while the panel is (re)mounting; `null`: nothing pending. */
  const pendingFocus = useRef<string | undefined | null>(null);
  const takePendingFocus = useCallback(() => {
    const p = pendingFocus.current;
    pendingFocus.current = null;
    return p;
  }, []);

  const noticeTimer = useRef<ReturnType<typeof setTimeout>>(undefined);
  const flash = useCallback((msg: string) => {
    setNotice(msg);
    clearTimeout(noticeTimer.current);
    // Long notices (e.g. what a .doc conversion lost) stay long enough to read: 4–12 s.
    noticeTimer.current = setTimeout(() => setNotice(null), Math.min(12_000, Math.max(4000, msg.length * 120)));
  }, []);

  const actions = useMemo<DocActions>(
    () => ({
      openDoc: (id) => setActiveId(id),
      saveDoc: (id, sheet?: string) =>
        void bridge
          ?.saveAs(id, sheet)
          .then((r) => r && flash(r.detached ? `已保存到 ${r.path}，并移到文件列表顶层，之后它有自己的对话` : `已保存到 ${r.path}`))
          .catch((e: Error) => flash(e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""))),
      openExternal: (id) =>
        void bridge?.openExternal(id).catch((e: Error) => flash(e.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""))),
      docs,
      // Tokens are kept for this run only.
      revealToken: (token) => revealToken(token) || (flash("找不到这个选区：应用重启后，之前消息里的选区不能再跳转"), false),
      revealRange,
    }),
    [flash, docs, revealToken, revealRange],
  );

  // Saves made in Word/Excel/WPS arrive as versions: say so, and follow them from the document that was opened.
  useEffect(() => {
    if (!bridge) return;
    const offImported = bridge.onExternalImported((e) => {
      flash(
        e.replacedNewer
          ? `已导入客户端中的修改：${e.name}。客户端里打开的是较早的内容，这之后在 Doc Studio 里做的修改已被替换，可在「变更记录」中找回`
          : `已导入客户端中的修改：${e.name}（可在「变更记录」中对比或撤销）`,
      );
    });
    const offError = bridge.onExternalError(flash);
    return () => {
      offImported();
      offError();
    };
  }, [flash]);

  /** Put the caret in the chat box (optionally with `text`), once the panel of the active group is there. */
  const focusChat = useCallback((text?: string) => {
    pendingFocus.current = text;
    requestAnimationFrame(() => {
      if (pendingFocus.current === null) return; // taken by a remounting panel
      pendingFocus.current = null;
      chatRef.current?.focus(text);
    });
  }, []);

  /** 让 AI 新写一个文件: the conversation of no file (what it writes becomes a file of its own), focused. */
  const startNewFile = useCallback(() => {
    pendingFocus.current = undefined;
    setActiveId(null);
    focusChat();
  }, [focusChat]);

  // Stable callbacks: the document and preview panels are memoized and must not re-render per token.
  const importDialog = useCallback(async () => {
    try {
      const imported = (await bridge?.importDialog()) ?? [];
      if (imported[0]) setActiveId(imported[imported.length - 1]!.id);
      const notes = conversionNotes(imported);
      if (notes) flash(notes);
    } catch (e) {
      flash((e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
    }
  }, [flash]);
  const onImport = useCallback(() => void importDialog(), [importDialog]);
  const openSettings = useCallback((tab: SettingsTab = "model") => {
    setSettingsTab(tab);
    setSettingsOpen(true);
  }, []);

  async function onDrop(e: DragEvent) {
    e.preventDefault();
    setDragging(false);
    if (!bridge) return;
    try {
      const { imported, errors } = await bridge.importFiles([...e.dataTransfer.files]);
      if (imported.length) setActiveId(imported[imported.length - 1]!.id);
      const notes = [conversionNotes(imported), ...errors].filter(Boolean);
      if (notes.length) flash(notes.join("；"));
    } catch (error) {
      flash((error as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, ""));
    }
  }

  const removeDoc = useCallback(async (doc: DocMeta) => {
    if (
      !bridge ||
      !window.confirm(
        doc.link
          ? `从列表移除「${doc.name}」？（不会删除电脑上的文件，之后可以重新导入）`
          : `从工作区移除「${doc.name}」？（不会影响你电脑上的原始文件）`,
      )
    )
      return;
    // A file with derived files: they go with it, or each becomes a file of its own (with its own conversation).
    const children = doc.rootId === doc.id ? docs.filter((d) => d.rootId === doc.id && d.id !== doc.id) : [];
    const withChildren =
      children.length > 0 &&
      window.confirm(`同时移除「${doc.name}」下面的 ${children.length} 个衍生文件？\n\n选「取消」则保留它们，各自移到文件列表顶层。`);
    const removed = [doc, ...(withChildren ? children : [])];
    // Only what was really removed counts: one can fail (on Windows, a file open in another program).
    const gone = new Set<string>();
    let failed: string | undefined;
    try {
      for (const d of removed) {
        await bridge.removeDoc(d.id);
        gone.add(d.id);
      }
      if (!withChildren) for (const c of children) await bridge.detachDoc(c.id);
    } catch (e) {
      failed = (e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, "");
    }
    if (failed) flash(`移除失败：${failed}`);
    // The group has no document left: forget its conversations (they stay on the server).
    if ((children.length > 0 && !failed) || !docs.some((d) => !gone.has(d.id) && d.rootId === doc.rootId)) {
      droppedGroups.current.add(doc.rootId);
      dropGroup(doc.rootId);
      for (const w of Object.values(watched)) if (w.groupKey === doc.rootId) stopWatching(w.sessionId);
    }
    setActiveId((cur) => (cur && gone.has(cur) ? null : cur));
  }, [docs, watched, stopWatching, flash]);
  const onRemove = useCallback((d: DocMeta) => void removeDoc(d), [removeDoc]);

  /** Show the tool result that made `docId` in the conversation on screen (it may still be loading). */
  const locateInChat = useCallback(
    (docId: string) => {
      let tries = 0;
      const find = () => {
        const hits = document.querySelectorAll<HTMLElement>(`[data-doc-result="${CSS.escape(docId)}"]`);
        const el = hits[hits.length - 1];
        if (!el) {
          if (++tries < 20) return void setTimeout(find, 150);
          return flash("在当前对话里没有找到生成它的消息，可能在这个文件的历史对话里");
        }
        for (let p = el.parentElement; p; p = p.parentElement) if (p instanceof HTMLDetailsElement) p.open = true;
        el.scrollIntoView({ block: "center", behavior: "smooth" });
        el.classList.add("ring-2", "ring-primary/60");
        setTimeout(() => el.classList.remove("ring-2", "ring-primary/60"), 1600);
      };
      find();
    },
    [flash],
  );
  const rowActions = useMemo<RowActions>(
    () => ({
      saveAs: (d) => actions.saveDoc(d.id),
      locate: (d) => {
        setActiveId(d.id);
        locateInChat(d.id);
      },
    }),
    [actions, locateInChat],
  );
  // Double-click in the list: open the file in Word/Excel/WPS. The preview does it (it asks to save
  // unsaved changes first); `n` makes the same file ask again.
  const [openRequest, setOpenRequest] = useState<{ id: string; n: number } | null>(null);
  const onOpenInClient = useCallback((id: string) => {
    setActiveId(id);
    setOpenRequest((r) => ({ id, n: (r?.n ?? 0) + 1 }));
  }, []);

  // First launch on an empty workspace: the welcome dialog, then the tour; again from 帮助 → 功能导览.
  const [onboarding, setOnboarding] = useState<"welcome" | "tour" | null>(null);
  const onboardingChecked = useRef(false);
  useEffect(() => {
    if (!docsLoaded || onboardingChecked.current) return;
    onboardingChecked.current = true;
    if (!location.hash.includes("doc=") && shouldShowOnboarding(allDocs.length)) setOnboarding("welcome");
  }, [docsLoaded, allDocs.length]);
  useEffect(() => bridge?.onMenuCommand((cmd) => cmd === "tour" && setOnboarding("welcome")), []);
  // An outside edit pulled into a working copy that had nothing unsaved: say so once.
  const allDocsRef = useRef(allDocs);
  allDocsRef.current = allDocs;
  useEffect(
    () =>
      bridge?.onOriginalPulled((id) => {
        const name = allDocsRef.current.find((d) => d.id === id)?.name;
        flash(name ? `已同步「${name}」在电脑上的修改` : "已同步电脑上原文件的修改");
      }),
    [flash],
  );
  const endOnboarding = useCallback(() => {
    markOnboardingDone();
    setOnboarding(null);
  }, []);
  const trySamples = useCallback(async () => {
    const imported = (await bridge?.importSamples()) ?? [];
    await refreshDocs();
    if (imported[0]) setActiveId(imported[0].id);
    setOnboarding("tour");
  }, [refreshDocs]);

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
        // Left for good only when the pointer goes outside (or the drag is cancelled): moving between the
        // panels inside also fires dragleave, with the element entered as relatedTarget.
        onDragLeave={(e) => !(e.relatedTarget instanceof Node && e.currentTarget.contains(e.relatedTarget)) && setDragging(false)}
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
                onImport={onImport}
                onNew={startNewFile}
                onRemove={onRemove}
                onSettings={() => openSettings()}
                activity={activity}
                actions={rowActions}
                onOpenInClient={onOpenInClient}
              />
            </ResizablePanel>

            <ResizableHandle
              className="transition-colors hover:bg-primary/40 data-[separator=active]:bg-primary/60"
            />

            <ResizablePanel id="chat" minSize={320} className="flex min-w-0">
              {groupKey !== null && (
                <ChatPanel
                  key={`${groupKey}:${sessionNonce}`}
                  ref={chatRef}
                  groupKey={groupKey}
                  groupDoc={groupDoc}
                  docs={docs}
                  activeDoc={activeDoc}
                  selection={chatSelection}
                  onClearSelection={() => setSelection(null)}
                  pinned={pinned}
                  fileRefs={fileRefs}
                  onFileRefs={setFileRefs}
                  onSent={clearPinned}
                  onCarryDraft={carryDraft}
                  onRevealSelection={revealSelection}
                  onRetoken={retokened}
                  needsModel={needsModel}
                  onOpenSettings={() => openSettings()}
                  onOpenDoc={openFromChat}
                  takePendingFocus={takePendingFocus}
                  onSwitchSession={switchSession}
                  onDeleteSession={deleteSession}
                  onLeave={onLeave}
                  onActivity={setChatActivity}
                  isGroupDropped={isGroupDropped}
                />
              )}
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
              <aside data-tour="preview" className="flex min-w-0 flex-1 flex-col">
                <PreviewPanel
                  doc={activeDoc}
                  opening={opening}
                  onSave={actions.saveDoc}
                  onOpenExternal={actions.openExternal}
                  openRequest={openRequest}
                  onOpenDoc={setActiveId}
                  onSelectionChange={setSelection}
                  flash={flash}
                  docs={allDocs}
                  aiBusy={aiBusy}
                  hasSelection={current !== null}
                  onPinSelection={pinCurrent}
                  reveal={reveal}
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
          <div className="absolute top-16 left-1/2 z-50 max-w-[min(40rem,90%)] -translate-x-1/2 rounded-lg border border-sky-200 bg-sky-50 px-4 py-2 text-sm text-sky-900 shadow-lg dark:border-sky-800 dark:bg-sky-950 dark:text-sky-100">
            {notice}
          </div>
        )}
        <WelcomeDialog
          // Hidden while signing in from it (Settings opens on top), back once that closes.
          open={onboarding === "welcome" && !settingsOpen}
          needsModel={needsModel}
          onSignIn={() => openSettings()}
          onTrySamples={trySamples}
          onImport={() => {
            endOnboarding();
            void importDialog();
          }}
          onTour={() => setOnboarding("tour")}
          onSkip={endOnboarding}
        />
        {onboarding === "tour" && <Tour onClose={endOnboarding} />}
        <SettingsDialog open={settingsOpen} onOpenChange={setSettingsOpen} initialTab={settingsTab} />
      </div>
    </DocActionsContext.Provider>
  );
}


/** What converting legacy files on import did (e.g. a .doc turned into .docx), for a notice. */
function conversionNotes(imported: DocMeta[]): string {
  const notes = imported.flatMap((m) => (m.source.kind === "import" && m.source.convertedFrom ? [`「${m.name}」${m.source.convertedFrom.note}`] : []));
  return notes.join("；");
}
