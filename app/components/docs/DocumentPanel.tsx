import {
  AppWindow,
  Check,
  ChevronDown,
  ChevronRight,
  FileInput,
  FileQuestion,
  FileSpreadsheet,
  FileType2,
  Folder,
  FolderOpen,
  FolderPlus,
  FolderX,
  FolderSearch,
  Loader2,
  MessageCircleQuestion,
  Plus,
  Settings,
  X,
} from "lucide-react";
import { memo, useCallback, useEffect, useMemo, useRef, useState } from "react";
import { ContextMenu, DropdownMenu } from "radix-ui";
import { Button } from "@/components/ui/button";
import { Tooltip, TooltipContent, TooltipTrigger } from "@/components/ui/tooltip";
import type { DraftSummary } from "@/hooks/useDocs";
import { bridge, type DocMeta, type FileNode, type FileTree } from "@/lib/bridge";
import { isMac, MOD } from "@/lib/keys";
import { cn } from "@/lib/utils";
import type { Activity } from "@/lib/background-sessions";
import { DOC_DRAG_TYPE } from "@/lib/mentions";
import { UpdateButton } from "@/components/update/UpdateButton";
import { docIcon } from "./docIcon";
import type { BlankKind } from "./NewDocDialog";

/** Folders the user opened in the tree (survives restarts). */
const EXPANDED_KEY = "doc-studio.expandedFolders";
/** A file of the tree being dragged (its path): dropped on a folder, it moves there. */
const FILE_DRAG_TYPE = "application/x-doc-studio-file";
/** 最近 rows shown before 显示全部. */
const RECENT_SHOWN = 8;

function readExpanded(): Set<string> {
  try {
    const raw = JSON.parse(localStorage.getItem(EXPANDED_KEY) ?? "[]");
    return new Set(Array.isArray(raw) ? raw.filter((x): x is string => typeof x === "string") : []);
  } catch {
    return new Set();
  }
}
function writeExpanded(paths: Set<string>) {
  try {
    localStorage.setItem(EXPANDED_KEY, JSON.stringify([...paths]));
  } catch {
    // Storage unavailable: folders just won't stay open.
  }
}

const sep = () => (bridge?.platform === "win32" ? "\\" : "/");
const dirname = (p: string) => p.slice(0, Math.max(0, p.lastIndexOf(sep()))) || p;
const basename = (p: string) => p.slice(p.lastIndexOf(sep()) + 1);
/** `p` is `root` or inside it. */
const within = (root: string, p: string) => p === root || p.startsWith(root + sep());
const message = (e: unknown) => (e as Error).message.replace(/^Error invoking remote method '[^']+': (Error: )?/, "");
const fail = (e: unknown) => window.alert(message(e));

const FORMAT_BY_EXT: Record<string, DocMeta["format"]> = { docx: "word", doc: "word", md: "report" };
const iconFor = (name: string) => docIcon(FORMAT_BY_EXT[name.slice(name.lastIndexOf(".") + 1).toLowerCase()] ?? "excel");

type Props = {
  docs: DocMeta[];
  drafts: DraftSummary;
  activeId: string | null;
  onSelect: (id: string) => void;
  /** Open a file of the folder (it becomes a document on first open). */
  onOpenFile: (path: string) => void;
  onImport: () => void;
  /** Start creating a blank document in `dir` (asks for its name). */
  onNew: (kind: BlankKind, dir?: string) => void;
  /** Remove a document: its file goes to the trash when in the folder, else it only leaves the app. */
  onRemove: (doc: DocMeta) => void;
  /** 最近: ids of the documents used lately, newest first. */
  recent: string[];
  /** Take a document off 最近 (its file stays). */
  onRemoveRecent: (id: string) => void;
  onSettings: () => void;
  /** Conversations working, or waiting on the user, off screen; by the key `activityKey` gives. */
  activity?: Record<string, Activity>;
  activityKey: (doc: DocMeta) => string;
};

/** The sidebar: the file folder as a tree, then documents kept from other places. */
function DocumentPanelImpl({ docs, drafts, activeId, onSelect, onOpenFile, onImport, onNew, onRemove, recent, onRemoveRecent, onSettings, activity, activityKey }: Props) {
  const [tree, setTree] = useState<FileTree | null>(null);
  const load = useCallback(async () => {
    if (bridge) setTree(await bridge.files.tree().catch(() => null));
  }, []);
  useEffect(() => {
    void load();
    return bridge?.files.onChanged(() => void load());
  }, [load]);
  const root = tree?.root ?? null;

  const byPath = useMemo(() => new Map(docs.flatMap((d) => (d.link && !d.link.missing ? [[d.link.path, d] as const] : []))), [docs]);
  // 最近: wherever the files are (most come from Downloads, the desktop or a chat app, not the folder).
  const recentDocs = useMemo(() => {
    const byId = new Map(docs.map((d) => [d.id, d]));
    return recent.flatMap((id) => byId.get(id) ?? []);
  }, [docs, recent]);
  const [showAllRecent, setShowAllRecent] = useState(false);
  const shownRecent = showAllRecent ? recentDocs : recentDocs.slice(0, RECENT_SHOWN);
  const [folderList, setFolderList] = useState<{ folders: string[]; defaultFolder: string }>({ folders: [], defaultFolder: "" });
  /** Set while the × of an entry of 最近的文件夹 is pressed. */
  const removing = useRef(false);
  const loadFolders = () => void bridge?.recentFolders().then(setFolderList, () => setFolderList({ folders: [], defaultFolder: "" }));
  const active = docs.find((d) => d.id === activeId);
  const activePath = active?.link && !active.link.missing ? active.link.path : null;

  const [expanded, setExpanded] = useState(readExpanded);
  const setOpen = useCallback((p: string, open: boolean) => {
    setExpanded((prev) => {
      if (prev.has(p) === open) return prev;
      const next = new Set(prev);
      if (open) next.add(p);
      else next.delete(p);
      writeExpanded(next);
      return next;
    });
  }, []);
  // The open document's folders unfold.
  useEffect(() => {
    if (!root || !activePath || !within(root, activePath)) return;
    for (let d = dirname(activePath); d !== root && within(root, d); d = dirname(d)) setOpen(d, true);
  }, [root, activePath, setOpen]);

  /** Where 新建 puts a document: the folder last clicked, or the open file's folder. */
  const [selectedDir, setSelectedDir] = useState<string | null>(null);
  const targetDir = (selectedDir && root && within(root, selectedDir) ? selectedDir : null) ?? (activePath && root && within(root, activePath) ? dirname(activePath) : root) ?? undefined;

  const [renaming, setRenaming] = useState<string | null>(null);
  const rename = async (p: string, name: string) => {
    setRenaming(null);
    if (!bridge || !name.trim() || name === basename(p)) return;
    await bridge.files.rename(p, name).catch(fail);
  };
  const newFolder = async (parent: string) => {
    if (!bridge) return;
    try {
      const p = await bridge.files.mkdir(parent);
      setOpen(parent, true);
      await load();
      setRenaming(p);
    } catch (e) {
      fail(e);
    }
  };
  const trash = async (p: string, dir: boolean) => {
    if (!bridge || !window.confirm(`把「${basename(p)}」${dir ? "（及其中所有文件）" : ""}移到废纸篓？`)) return;
    await bridge.files.trash(p).catch(fail);
  };
  const move = async (from: string, dest: string) => {
    if (!bridge || dirname(from) === dest || from === dest) return;
    await bridge.files.move(from, dest).catch(fail);
  };

  // Menu ⌘O and 新建文档…: "new" opens the format menu below rather than guessing a format.
  const [newOpen, setNewOpen] = useState(false);
  const importRef = useRef(onImport);
  importRef.current = onImport;
  useEffect(
    () =>
      bridge?.onMenuCommand((cmd) => {
        if (cmd === "import") importRef.current();
        else if (cmd === "newDoc") setNewOpen(true);
      }),
    [],
  );

  const ctx: TreeCtx = {
    byPath,
    drafts,
    activePath,
    expanded,
    renaming,
    activity,
    activityKey,
    setOpen,
    select: (p, dir) => setSelectedDir(dir ? p : dirname(p)),
    open: (p) => {
      const doc = byPath.get(p);
      if (doc) onSelect(doc.id);
      else onOpenFile(p);
    },
    startRename: setRenaming,
    rename,
    newFolder,
    newDoc: onNew,
    trash,
    move,
  };

  const empty = tree !== null && tree.nodes.length === 0 && recentDocs.length === 0;
  return (
    <aside className="flex min-w-0 flex-1 flex-col bg-muted/60">
      {/* Top row is the window title bar on macOS: traffic lights sit at its left, the row drags the window. */}
      <div className={cn("flex h-13 shrink-0 items-center justify-end pr-3", isMac ? "pl-20 [-webkit-app-region:drag]" : "pl-3")}>
        <div data-tour="docs-actions" className="flex items-center gap-0.5 [-webkit-app-region:no-drag]">
          <Tooltip>
            <TooltipTrigger asChild>
              <Button variant="ghost" size="icon-sm" onClick={onImport} disabled={!bridge} aria-label="打开文件">
                <FileInput />
              </Button>
            </TooltipTrigger>
            <TooltipContent>打开电脑上的文件（{MOD}O，也可拖入窗口）</TooltipContent>
          </Tooltip>
          <DropdownMenu.Root open={newOpen} onOpenChange={setNewOpen}>
            <Tooltip>
              <TooltipTrigger asChild>
                <DropdownMenu.Trigger asChild>
                  <Button variant="ghost" size="icon-sm" disabled={!bridge} aria-label="新建">
                    <Plus />
                  </Button>
                </DropdownMenu.Trigger>
              </TooltipTrigger>
              <TooltipContent>新建</TooltipContent>
            </Tooltip>
            <DropdownMenu.Portal>
              <DropdownMenu.Content align="end" sideOffset={4} className={MENU_CLASS}>
                <MenuItem icon={<FileType2 className="text-blue-600" />} label="新建 Word 文档" onSelect={() => onNew("word", targetDir)} />
                <MenuItem icon={<FileSpreadsheet className="text-green-600" />} label="新建 Excel 表格" onSelect={() => onNew("excel", targetDir)} />
                {targetDir && <MenuItem icon={<FolderPlus />} label="新建文件夹" onSelect={() => void newFolder(targetDir)} />}
                <DropdownMenu.Separator className="my-1 h-px bg-border" />
                <MenuItem icon={<FolderOpen />} label="打开文件夹…" onSelect={() => void bridge?.chooseFolder().catch(fail)} />
              </DropdownMenu.Content>
            </DropdownMenu.Portal>
          </DropdownMenu.Root>
        </div>
      </div>

      <div className="px-4 pt-1 pb-4 text-base font-semibold">Doc Studio</div>

      <div data-tour="doc-list" className="min-h-0 flex-1 overflow-y-auto px-2 pb-2">
        {recentDocs.length > 0 && (
          <>
            <div className="px-2 pb-1.5 text-xs font-medium tracking-wide text-muted-foreground">最近</div>
            {shownRecent.map((d) => (
              <RecentRow
                key={d.id}
                doc={d}
                root={root}
                draft={drafts[d.id]}
                active={d.id === activeId}
                activity={activity?.[activityKey(d)]}
                onSelect={onSelect}
                onRemoveRecent={onRemoveRecent}
                onRemove={onRemove}
              />
            ))}
            {recentDocs.length > RECENT_SHOWN && (
              <button
                type="button"
                onClick={() => setShowAllRecent(!showAllRecent)}
                className="px-2 py-1 text-[11px] text-muted-foreground hover:text-foreground"
              >
                {showAllRecent ? "收起" : `显示全部 ${recentDocs.length} 个`}
              </button>
            )}
          </>
        )}

        {root && (
          <ContextMenu.Root>
            <ContextMenu.Trigger asChild>
              <div
                className={cn("group flex items-center gap-1 px-2 pb-1.5 text-xs font-medium tracking-wide text-muted-foreground", recentDocs.length > 0 && "mt-3")}
                title={root}
                onClick={() => setSelectedDir(root)}
                {...dropTarget(root, move)}
              >
                <DropdownMenu.Root onOpenChange={(open) => open && loadFolders()}>
                  <DropdownMenu.Trigger asChild>
                    <button
                      type="button"
                      onClick={(e) => e.stopPropagation()}
                      className="flex min-w-0 flex-1 items-center gap-1 rounded px-0 text-left hover:text-foreground"
                      title={`文件夹：${root}（点击切换）`}
                    >
                      <Folder className="size-3.5 shrink-0" />
                      <span className="truncate">{basename(root)}</span>
                      <ChevronDown className="size-3 shrink-0" />
                    </button>
                  </DropdownMenu.Trigger>
                  <DropdownMenu.Portal>
                    <DropdownMenu.Content align="start" sideOffset={4} className={cn(MENU_CLASS, "max-w-80")}>
                      <DropdownMenu.Label className="px-2 py-1 text-[11px] text-muted-foreground">最近的文件夹</DropdownMenu.Label>
                      {folderList.folders.map((f) => (
                        <DropdownMenu.Item
                          key={f}
                          title={f}
                          onSelect={(e) => {
                            // The × inside the item: remove, don't switch (the menu stays open).
                            if (removing.current) {
                              removing.current = false;
                              e.preventDefault();
                              return;
                            }
                            if (f !== root) void bridge?.switchFolder(f).catch(fail);
                          }}
                          className="group/item flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none select-none data-[highlighted]:bg-accent [&_svg]:size-4"
                        >
                          {f === root ? <Check /> : <span className="size-4 shrink-0" />}
                          <span className="min-w-0 flex-1 truncate">{basename(f)}</span>
                          {/* The folder shown here is closed below; the default one can't be removed. */}
                          {f !== root && f !== folderList.defaultFolder && (
                            <button
                              type="button"
                              aria-label={`从最近的文件夹中移除「${basename(f)}」`}
                              title="从列表移除（不会删除文件夹）"
                              // The pointer down must reach the item: stopped, Radix "clicks" the item on pointer
                              // up and switches. Flag it instead, so the item's onSelect skips the switch.
                              onPointerDown={() => {
                                removing.current = true;
                              }}
                              onClick={(e) => {
                                e.stopPropagation();
                                e.preventDefault();
                                removing.current = false;
                                void bridge?.forgetFolder(f).then(loadFolders, fail);
                              }}
                              className="invisible rounded p-0.5 text-muted-foreground group-hover/item:visible hover:bg-foreground/10 hover:text-foreground [&_svg]:size-3.5"
                            >
                              <X />
                            </button>
                          )}
                        </DropdownMenu.Item>
                      ))}
                      <DropdownMenu.Separator className="my-1 h-px bg-border" />
                      <MenuItem icon={<FolderOpen />} label="打开文件夹…" onSelect={() => void bridge?.chooseFolder().catch(fail)} />
                      <MenuItem icon={<AppWindow />} label="在新窗口中打开文件夹…" onSelect={() => void bridge?.openFolder().catch(fail)} />
                      {root !== folderList.defaultFolder && folderList.defaultFolder && (
                        <MenuItem
                          icon={<FolderX />}
                          label="关闭这个文件夹"
                          title={`回到默认文件夹「${basename(folderList.defaultFolder)}」，这个文件夹从列表中移除（不会删除文件）`}
                          onSelect={() => void bridge?.closeFolder().catch(fail)}
                        />
                      )}
                    </DropdownMenu.Content>
                  </DropdownMenu.Portal>
                </DropdownMenu.Root>
                <IconButton label="新建文件夹" onClick={() => void newFolder(root)}>
                  <FolderPlus className="size-3.5" />
                </IconButton>
                <IconButton label="在文件夹中显示" onClick={() => void bridge?.revealFolder().catch(fail)}>
                  <FolderSearch className="size-3.5" />
                </IconButton>
              </div>
            </ContextMenu.Trigger>
            <ContextMenu.Portal>
              <ContextMenu.Content className={MENU_CLASS}>
                <CtxItem label="新建 Word 文档" onSelect={() => onNew("word", root)} />
                <CtxItem label="新建 Excel 表格" onSelect={() => onNew("excel", root)} />
                <CtxItem label="新建文件夹" onSelect={() => void newFolder(root)} />
                <ContextMenu.Separator className="my-1 h-px bg-border" />
                <CtxItem label="在文件夹中显示" onSelect={() => void bridge?.revealFolder().catch(fail)} />
                <ContextMenu.Separator className="my-1 h-px bg-border" />
                <CtxItem label="打开其他文件夹…" onSelect={() => void bridge?.chooseFolder().catch(fail)} />
                <CtxItem label="在新窗口中打开文件夹…" onSelect={() => void bridge?.openFolder().catch(fail)} />
              </ContextMenu.Content>
            </ContextMenu.Portal>
          </ContextMenu.Root>
        )}

        {empty && (
          <div className="mt-2 grid gap-1.5">
            {(
              [
                [<FileType2 key="w" className="size-4 text-blue-600" />, "新建 Word 文档", () => onNew("word", targetDir)],
                [<FileSpreadsheet key="x" className="size-4 text-green-600" />, "新建 Excel 表格", () => onNew("excel", targetDir)],
                [<FileInput key="i" className="size-4" />, "打开 Excel / CSV / Word", onImport],
                [<FolderOpen key="f" className="size-4" />, "打开文件夹", () => void bridge?.chooseFolder().catch(fail)],
              ] as const
            ).map(([icon, label, run]) => (
              <button
                key={label}
                type="button"
                onClick={run}
                disabled={!bridge}
                className="flex w-full items-center gap-2 rounded-lg border border-dashed px-3 py-2.5 text-xs text-muted-foreground hover:bg-accent/50 hover:text-foreground"
              >
                {icon}
                {label}
              </button>
            ))}
          </div>
        )}

        {tree?.nodes.map((n) => <TreeNode key={n.path} node={n} depth={0} ctx={ctx} />)}
        {tree?.truncated && <div className="px-2 py-1 text-[11px] text-muted-foreground">文件太多，只显示了一部分</div>}

      </div>

      <UpdateButton />
      <div data-tour="settings" className="flex items-center gap-1 border-t p-2">
        <Button variant="ghost" size="sm" className="flex-1 justify-start text-muted-foreground" onClick={onSettings}>
          <Settings /> 设置
          <kbd className="ml-auto text-[10px] text-muted-foreground/70">{bridge?.platform === "darwin" ? "⌘," : "Ctrl+,"}</kbd>
        </Button>
        <Tooltip>
          <TooltipTrigger asChild>
            <Button variant="ghost" size="icon-sm" disabled={!bridge} onClick={() => void bridge?.revealFolder().catch(fail)}>
              <FolderOpen />
            </Button>
          </TooltipTrigger>
          <TooltipContent>在{bridge?.platform === "darwin" ? "访达" : "资源管理器"}中打开文件夹</TooltipContent>
        </Tooltip>
      </div>
    </aside>
  );
}

type TreeCtx = {
  byPath: Map<string, DocMeta>;
  drafts: DraftSummary;
  activePath: string | null;
  expanded: Set<string>;
  renaming: string | null;
  activity?: Record<string, Activity>;
  activityKey: (doc: DocMeta) => string;
  setOpen: (p: string, open: boolean) => void;
  select: (p: string, dir: boolean) => void;
  open: (p: string) => void;
  startRename: (p: string) => void;
  rename: (p: string, name: string) => Promise<void>;
  newFolder: (parent: string) => Promise<void>;
  newDoc: (kind: BlankKind, dir?: string) => void;
  trash: (p: string, dir: boolean) => Promise<void>;
  move: (from: string, dest: string) => Promise<void>;
};

/** Drop target for files dragged within the tree: they move into `dir`. */
function dropTarget(dir: string, move: (from: string, dest: string) => Promise<void>) {
  return {
    onDragOver: (e: React.DragEvent) => {
      if (!e.dataTransfer.types.includes(FILE_DRAG_TYPE)) return;
      e.preventDefault();
      e.stopPropagation();
      e.dataTransfer.dropEffect = "move";
      e.currentTarget.classList.add("bg-primary/10");
    },
    onDragLeave: (e: React.DragEvent) => e.currentTarget.classList.remove("bg-primary/10"),
    onDrop: (e: React.DragEvent) => {
      const from = e.dataTransfer.getData(FILE_DRAG_TYPE);
      e.currentTarget.classList.remove("bg-primary/10");
      if (!from) return;
      e.preventDefault();
      e.stopPropagation();
      void move(from, dir);
    },
  };
}

function TreeNode({ node, depth, ctx }: { node: FileNode; depth: number; ctx: TreeCtx }) {
  const open = Boolean(node.dir && ctx.expanded.has(node.path));
  const doc = node.dir ? undefined : ctx.byPath.get(node.path);
  const draft = doc ? ctx.drafts[doc.id] : undefined;
  const activity = doc ? ctx.activity?.[ctx.activityKey(doc)] : undefined;
  const active = !node.dir && ctx.activePath === node.path;
  const { Icon, color } = node.dir ? { Icon: Folder, color: "text-muted-foreground" } : iconFor(node.name);
  const activate = () => {
    ctx.select(node.path, Boolean(node.dir));
    if (node.dir) ctx.setOpen(node.path, !open);
    else ctx.open(node.path);
  };
  return (
    <>
      <ContextMenu.Root>
        <ContextMenu.Trigger asChild>
          <div
            role="button"
            tabIndex={0}
            onClick={activate}
            onKeyDown={(e) => {
              if (e.key === "Enter" && ctx.renaming !== node.path) activate();
              if (e.key === "F2") ctx.startRename(node.path);
            }}
            draggable={ctx.renaming !== node.path}
            onDragStart={(e) => {
              e.dataTransfer.setData(FILE_DRAG_TYPE, node.path);
              // A document can also be dropped on the chat to mention it.
              if (doc) {
                e.dataTransfer.setData(DOC_DRAG_TYPE, doc.id);
                e.dataTransfer.setData("text/plain", `@${doc.name} `);
              }
              e.dataTransfer.effectAllowed = "copyMove";
            }}
            {...(node.dir ? dropTarget(node.path, ctx.move) : {})}
            style={{ paddingLeft: 8 + depth * 14 }}
            className={cn(
              "group flex cursor-default items-center gap-1.5 rounded-md py-1.5 pr-2 text-sm hover:bg-foreground/5",
              active && "bg-foreground/[0.07]",
            )}
            title={node.path}
          >
            <span className="-ml-1 flex size-4 shrink-0 items-center justify-center text-muted-foreground">
              {node.dir && <ChevronRight className={cn("size-3.5 transition-transform", open && "rotate-90")} />}
            </span>
            <Icon className={cn("size-4 shrink-0", color)} />
            {ctx.renaming === node.path ? (
              <RenameInput name={node.name} dir={Boolean(node.dir)} onDone={(name) => void ctx.rename(node.path, name)} />
            ) : (
              <span className="min-w-0 flex-1 truncate">{node.name}</span>
            )}
            {draft && (
              <span
                className={cn("size-1.5 shrink-0 rounded-full", draft.pending ? "bg-amber-500" : "bg-sky-500")}
                title={draft.pending ? `${draft.pending} 处 AI 修改待确认` : "正在保存修改…"}
              />
            )}
            <ActivityMark activity={activity} />
          </div>
        </ContextMenu.Trigger>
        <ContextMenu.Portal>
          <ContextMenu.Content className={MENU_CLASS}>
            {node.dir ? (
              <>
                <CtxItem label="新建 Word 文档" onSelect={() => ctx.newDoc("word", node.path)} />
                <CtxItem label="新建 Excel 表格" onSelect={() => ctx.newDoc("excel", node.path)} />
                <CtxItem label="新建文件夹" onSelect={() => void ctx.newFolder(node.path)} />
              </>
            ) : (
              <>
                <CtxItem label="打开" onSelect={() => ctx.open(node.path)} />
                <CtxItem label="创建副本" onSelect={() => void bridge?.files.duplicate(node.path).catch(fail)} />
              </>
            )}
            <ContextMenu.Separator className="my-1 h-px bg-border" />
            <CtxItem label="重命名" onSelect={() => ctx.startRename(node.path)} />
            <CtxItem label="在文件夹中显示" onSelect={() => void bridge?.files.reveal(node.path).catch(fail)} />
            <ContextMenu.Separator className="my-1 h-px bg-border" />
            <CtxItem label="移到废纸篓" destructive onSelect={() => void ctx.trash(node.path, Boolean(node.dir))} />
          </ContextMenu.Content>
        </ContextMenu.Portal>
      </ContextMenu.Root>
      {open && node.children?.map((c) => <TreeNode key={c.path} node={c} depth={depth + 1} ctx={ctx} />)}
      {open && node.children?.length === 0 && (
        <div style={{ paddingLeft: 8 + (depth + 1) * 14 + 22 }} className="py-1 text-[11px] text-muted-foreground/70">
          空文件夹
        </div>
      )}
    </>
  );
}

/** Inline rename: a file's name is selected without its extension. */
function RenameInput({ name, dir, onDone }: { name: string; dir: boolean; onDone: (name: string) => void }) {
  const ref = useRef<HTMLInputElement>(null);
  const done = useRef(false);
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    el.focus();
    const dot = dir ? -1 : name.lastIndexOf(".");
    el.setSelectionRange(0, dot > 0 ? dot : name.length);
  }, [name, dir]);
  const finish = (value: string) => {
    if (done.current) return;
    done.current = true;
    onDone(value);
  };
  return (
    <input
      ref={ref}
      defaultValue={name}
      aria-label="新名称"
      onClick={(e) => e.stopPropagation()}
      onKeyDown={(e) => {
        e.stopPropagation();
        if (e.key === "Enter") finish(e.currentTarget.value);
        if (e.key === "Escape") finish(name);
      }}
      onBlur={(e) => finish(e.currentTarget.value)}
      className="min-w-0 flex-1 rounded border bg-background px-1 text-sm outline-none focus:ring-1 focus:ring-ring"
    />
  );
}

/** A row of 最近: the file's name, and where it is (the folder it sits in). */
function RecentRow({
  doc,
  root,
  draft,
  active,
  activity,
  onSelect,
  onRemoveRecent,
  onRemove,
}: {
  doc: DocMeta;
  root: string | null;
  draft?: { changes: number; pending: number };
  active: boolean;
  activity?: Activity;
  onSelect: (id: string) => void;
  onRemoveRecent: (id: string) => void;
  onRemove: (doc: DocMeta) => void;
}) {
  const { Icon, color } = docIcon(doc.format);
  const missing = Boolean(doc.link?.missing);
  // The folder it sits in: enough to tell 下载 from 桌面 (the full path is in the tooltip).
  const where = !doc.link ? "只在 Doc Studio 中" : doc.link.path === root ? "" : basename(dirname(doc.link.path));
  return (
    <div
      role="button"
      tabIndex={0}
      onClick={() => onSelect(doc.id)}
      onKeyDown={(e) => e.key === "Enter" && onSelect(doc.id)}
      draggable
      onDragStart={(e) => {
        e.dataTransfer.setData(DOC_DRAG_TYPE, doc.id);
        e.dataTransfer.setData("text/plain", `@${doc.name} `);
        e.dataTransfer.effectAllowed = "copy";
      }}
      className={cn("group flex cursor-default items-center gap-1.5 rounded-md py-1.5 pr-2 pl-2 text-sm hover:bg-foreground/5", active && "bg-foreground/[0.07]")}
      title={doc.link ? (missing ? `找不到原文件：${doc.link.path}` : doc.link.path) : `${doc.name}（只保存在 Doc Studio 中）`}
    >
      <span className="-ml-1 size-4 shrink-0" />
      <Icon className={cn("size-4 shrink-0", color)} />
      <span className="flex min-w-0 flex-1 items-baseline gap-1.5">
        <span className={cn("min-w-0 truncate", missing && "text-muted-foreground line-through")}>{doc.name}</span>
        {where && <span className="max-w-[45%] shrink-0 truncate text-[11px] text-muted-foreground">{where}</span>}
      </span>
      {missing && (
        <span className="flex shrink-0 items-center gap-0.5 rounded bg-amber-500/15 px-1 text-[10px] leading-4 text-amber-700 dark:text-amber-400">
          <FileQuestion className="size-3" />
          找不到原文件
        </span>
      )}
      {draft && (
        <span
          className={cn("size-1.5 shrink-0 rounded-full", draft.pending ? "bg-amber-500" : "bg-sky-500")}
          title={draft.pending ? `${draft.pending} 处 AI 修改待确认` : "正在保存修改…"}
        />
      )}
      <ActivityMark activity={activity} />
      {doc.link && (
        <IconButton
          label={missing ? "重新定位原文件…" : "在文件夹中显示原文件"}
          className={missing ? "visible text-amber-600" : undefined}
          onClick={() => void (missing ? bridge?.relocate(doc.id) : bridge?.revealOriginal(doc.id))?.catch(fail)}
        >
          <FolderSearch className="size-3.5" />
        </IconButton>
      )}
      {/* A document with no file left can only be removed altogether; any other just leaves 最近. */}
      <IconButton label={doc.link && !missing ? "从最近移除（不会删除文件）" : "从 Doc Studio 中移除"} onClick={() => (doc.link && !missing ? onRemoveRecent(doc.id) : onRemove(doc))}>
        <X className="size-3.5" />
      </IconButton>
    </div>
  );
}

function ActivityMark({ activity }: { activity?: Activity }) {
  if (activity === "busy")
    return (
      <span className="flex shrink-0 items-center" title="这个文档的对话正在后台处理">
        <Loader2 className="size-3.5 animate-spin text-muted-foreground" />
      </span>
    );
  if (activity === "waiting")
    return (
      <span className="flex shrink-0 items-center" title="这个文档的对话在等你确认或回答">
        <MessageCircleQuestion className="size-3.5 text-amber-500" />
      </span>
    );
  return null;
}

function IconButton({ label, onClick, className, children }: { label: string; onClick: () => void; className?: string; children: React.ReactNode }) {
  return (
    <button
      type="button"
      aria-label={label}
      title={label}
      onClick={(e) => {
        e.stopPropagation();
        onClick();
      }}
      className={cn("invisible shrink-0 rounded p-0.5 text-muted-foreground group-hover:visible hover:text-foreground", className)}
    >
      {children}
    </button>
  );
}

const MENU_CLASS = "z-50 min-w-44 rounded-md border bg-popover p-1 text-sm text-popover-foreground shadow-md";

function MenuItem({ icon, label, title, onSelect }: { icon: React.ReactNode; label: string; title?: string; onSelect: () => void }) {
  return (
    <DropdownMenu.Item
      onSelect={onSelect}
      title={title}
      className="flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none select-none data-[highlighted]:bg-accent [&_svg]:size-4"
    >
      {icon}
      <span>{label}</span>
    </DropdownMenu.Item>
  );
}

function CtxItem({ label, onSelect, destructive }: { label: string; onSelect: () => void; destructive?: boolean }) {
  return (
    <ContextMenu.Item
      onSelect={onSelect}
      className={cn(
        "flex cursor-default items-center gap-2 rounded-sm px-2 py-1.5 outline-none select-none data-[highlighted]:bg-accent",
        destructive && "text-destructive",
      )}
    >
      {label}
    </ContextMenu.Item>
  );
}

/** Memoized: App re-renders on every streamed token; this only needs to when its props change. */
export const DocumentPanel = memo(DocumentPanelImpl);
