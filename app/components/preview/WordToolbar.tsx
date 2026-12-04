import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Baseline,
  Bold,
  ChevronDown,
  Highlighter,
  Italic,
  Link,
  List,
  ListOrdered,
  Strikethrough,
  Underline,
} from "lucide-react";
import { type ReactNode, useEffect, useState } from "react";
import { MOD } from "@/lib/keys";
import { cn } from "@/lib/utils";
import type { Para } from "../../../agent/lib/formats/word/model";
import { HIGHLIGHT } from "./DocxPreview";
import type { CaretMarks } from "./wordSchema";

const COLORS = ["000000", "595959", "C00000", "E36C09", "BF8F00", "00B050", "0070C0", "7030A0"];
/** Word's highlight colors (by name, as Word stores them). */
const HIGHLIGHTS = ["yellow", "green", "cyan", "magenta", "red", "blue", "lightGray", "darkYellow"];
/** Font sizes in points, with their Chinese names. */
const SIZES: [number, string][] = [
  [9, "小五 9"],
  [10.5, "五号 10.5"],
  [12, "小四 12"],
  [14, "四号 14"],
  [15, "小三 15"],
  [16, "三号 16"],
  [18, "小二 18"],
  [22, "二号 22"],
  [26, "一号 26"],
  [36, "小初 36"],
];
/** Fonts offered (the names Word stores; a document's other fonts are shown as they are). */
const FONTS = ["宋体", "黑体", "微软雅黑", "楷体", "仿宋", "等线", "Times New Roman", "Arial", "Calibri"];
const ROLES: [Para["role"], string][] = [
  ["p", "正文"],
  ["title", "标题"],
  ["h1", "标题 1"],
  ["h2", "标题 2"],
  ["h3", "标题 3"],
  ["h4", "标题 4"],
  ["h5", "标题 5"],
  ["h6", "标题 6"],
  ["quote", "引用"],
];

export type ParagraphChange = { role?: Para["role"]; list?: "bullet" | "number" | "none"; align?: "left" | "center" | "right" | "justify" };

/**
 * The Word preview's toolbar: character formatting of the text being edited, and the paragraph
 * style, list and alignment of the current paragraph. Buttons don't take the focus from the editor.
 */
export function WordToolbar({
  marks,
  para,
  textActive,
  onMark,
  onStyle,
  onLink,
  onParagraph,
}: {
  /** Formatting at the caret (and where the link it's in goes). */
  marks: CaretMarks;
  /** The paragraph the paragraph tools act on. */
  para?: Para;
  /** The editor is open (character tools act on its selection). */
  textActive: boolean;
  onMark: (m: "bold" | "italic" | "underline" | "strike") => void;
  onStyle: (a: { color?: string | null; highlight?: string | null; size?: number | null; font?: string | null }) => void;
  /** Link the selection to an address; null: take the link off. */
  onLink: (url: string | null) => void;
  onParagraph: (change: ParagraphChange, label: string) => void;
}) {
  const [open, setOpen] = useState<"color" | "highlight" | "size" | "font" | "role" | "link" | null>(null);
  const [url, setUrl] = useState("");
  useEffect(() => {
    if (!open) return;
    const close = () => setOpen(null);
    window.addEventListener("pointerdown", close);
    window.addEventListener("blur", close);
    return () => {
      window.removeEventListener("pointerdown", close);
      window.removeEventListener("blur", close);
    };
  }, [open]);
  const btn = (active: boolean) =>
    cn("flex h-6 min-w-6 items-center justify-center rounded px-1 hover:bg-accent disabled:opacity-40 disabled:hover:bg-transparent [&_svg]:size-3.5", active && "bg-accent text-foreground");
  const pop = (children: ReactNode, className?: string) => (
    <div className={cn("absolute top-7 left-0 z-50 rounded-md border bg-popover p-1.5 text-popover-foreground shadow-md", className)} onPointerDown={(e) => e.stopPropagation()}>
      {children}
    </div>
  );
  const toggle = (k: typeof open) => {
    if (k === "link" && open !== "link") setUrl(marks.link && marks.link !== "（链接）" ? marks.link : "");
    setOpen(open === k ? null : k);
  };
  const noText = !textActive;
  const sizeLabel = marks.size ? (SIZES.find(([n]) => n === marks.size)?.[1].split(" ")[0] ?? String(marks.size)) : "字号";
  const role = para ? (ROLES.find(([r]) => r === para.role)?.[1] ?? `标题 ${para.role.slice(1)}`) : "样式";
  const list = para?.list ? (para.list.ordered ? "number" : "bullet") : "none";

  return (
    // Keep the editor's focus and selection: nothing here takes the focus.
    <div className="flex h-8 shrink-0 items-center gap-0.5 border-b px-2 text-muted-foreground" onMouseDown={(e) => e.preventDefault()}>
      <div className="relative">
        <button type="button" title="段落样式" disabled={!para} className={cn(btn(false), "w-16 justify-between text-xs")} onPointerDown={(e) => e.stopPropagation()} onClick={() => toggle("role")}>
          <span className="truncate">{role}</span>
          <ChevronDown />
        </button>
        {open === "role" &&
          pop(
            ROLES.map(([r, label]) => (
              <button
                key={r}
                type="button"
                className={cn("flex w-28 rounded px-2 py-1 text-left text-sm hover:bg-accent", para?.role === r && "bg-accent")}
                onClick={() => {
                  setOpen(null);
                  if (para && para.role !== r) onParagraph({ role: r }, `设为${label}`);
                }}
              >
                {label}
              </button>
            )),
          )}
      </div>
      <span className="mx-1 h-4 w-px bg-border" />
      <button type="button" title={`加粗（${MOD}B）`} disabled={noText} className={btn(!!marks.bold)} onClick={() => onMark("bold")}>
        <Bold />
      </button>
      <button type="button" title={`斜体（${MOD}I）`} disabled={noText} className={btn(!!marks.italic)} onClick={() => onMark("italic")}>
        <Italic />
      </button>
      <button type="button" title={`下划线（${MOD}U）`} disabled={noText} className={btn(!!marks.underline)} onClick={() => onMark("underline")}>
        <Underline />
      </button>
      <button type="button" title="删除线" disabled={noText} className={btn(!!marks.strike)} onClick={() => onMark("strike")}>
        <Strikethrough />
      </button>
      <div className="relative">
        <button type="button" title="文字颜色" disabled={noText} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => toggle("color")}>
          <Baseline style={marks.color ? { color: `#${marks.color}` } : undefined} />
        </button>
        {open === "color" &&
          pop(
            <div className="grid w-max grid-cols-4 gap-1">
              {COLORS.map((c) => (
                <button key={c} type="button" aria-label={`#${c}`} className="size-5 rounded border" style={{ background: `#${c}` }} onClick={() => (setOpen(null), onStyle({ color: c }))} />
              ))}
              <button type="button" className="col-span-4 rounded px-1 py-0.5 text-left text-xs hover:bg-accent" onClick={() => (setOpen(null), onStyle({ color: null }))}>
                默认颜色
              </button>
            </div>,
          )}
      </div>
      <div className="relative">
        <button type="button" title="突出显示" disabled={noText} className={btn(false)} onPointerDown={(e) => e.stopPropagation()} onClick={() => toggle("highlight")}>
          <Highlighter style={marks.highlight ? { color: HIGHLIGHT[marks.highlight] ?? `#${marks.highlight}` } : undefined} />
        </button>
        {open === "highlight" &&
          pop(
            <div className="grid w-max grid-cols-4 gap-1">
              {HIGHLIGHTS.map((h) => (
                <button key={h} type="button" aria-label={h} className="size-5 rounded border" style={{ background: HIGHLIGHT[h] }} onClick={() => (setOpen(null), onStyle({ highlight: h }))} />
              ))}
              <button type="button" className="col-span-4 rounded px-1 py-0.5 text-left text-xs hover:bg-accent" onClick={() => (setOpen(null), onStyle({ highlight: null }))}>
                无
              </button>
            </div>,
          )}
      </div>
      <div className="relative">
        <button type="button" title="字体" disabled={noText} className={cn(btn(false), "w-20 justify-between text-xs")} onPointerDown={(e) => e.stopPropagation()} onClick={() => toggle("font")}>
          <span className="truncate">{marks.font ?? "字体"}</span>
          <ChevronDown />
        </button>
        {open === "font" &&
          pop(
            <div className="max-h-72 w-40 overflow-y-auto">
              <button type="button" className="flex w-full rounded px-2 py-1 text-left text-sm hover:bg-accent" onClick={() => (setOpen(null), onStyle({ font: null }))}>
                默认
              </button>
              {(marks.font && !FONTS.includes(marks.font) ? [marks.font, ...FONTS] : FONTS).map((f) => (
                <button
                  key={f}
                  type="button"
                  className={cn("flex w-full rounded px-2 py-1 text-left text-sm hover:bg-accent", marks.font === f && "bg-accent")}
                  style={{ fontFamily: `"${f}", sans-serif` }}
                  onClick={() => (setOpen(null), onStyle({ font: f }))}
                >
                  {f}
                </button>
              ))}
            </div>,
          )}
      </div>
      <div className="relative">
        <button type="button" title="字号" disabled={noText} className={cn(btn(false), "w-14 justify-between text-xs")} onPointerDown={(e) => e.stopPropagation()} onClick={() => toggle("size")}>
          <span className="truncate">{sizeLabel}</span>
          <ChevronDown />
        </button>
        {open === "size" &&
          pop(
            <div className="max-h-72 w-28 overflow-y-auto">
              <button type="button" className="flex w-full rounded px-2 py-1 text-left text-sm hover:bg-accent" onClick={() => (setOpen(null), onStyle({ size: null }))}>
                默认
              </button>
              {SIZES.map(([n, label]) => (
                <button
                  key={n}
                  type="button"
                  className={cn("flex w-full rounded px-2 py-1 text-left text-sm hover:bg-accent", marks.size === n && "bg-accent")}
                  onClick={() => (setOpen(null), onStyle({ size: n }))}
                >
                  {label}
                </button>
              ))}
            </div>,
          )}
      </div>
      <div className="relative">
        <button type="button" title={marks.link ? `链接：${marks.link}` : "链接"} disabled={noText} className={btn(!!marks.link)} onPointerDown={(e) => e.stopPropagation()} onClick={() => toggle("link")}>
          <Link />
        </button>
        {open === "link" &&
          pop(
            <form
              className="flex w-72 flex-col gap-1.5"
              onSubmit={(e) => {
                e.preventDefault();
                setOpen(null);
                if (url.trim()) onLink(url);
              }}
            >
              <input
                // The box takes the focus (to type in); the editor gets it back from onLink.
                autoFocus
                value={url}
                placeholder="网址，如 example.com"
                className="h-7 rounded border bg-background px-2 text-sm text-foreground outline-none focus:ring-1 focus:ring-primary/60"
                onChange={(e) => setUrl(e.target.value)}
                onMouseDown={(e) => e.stopPropagation()}
                onKeyDown={(e) => e.key === "Escape" && setOpen(null)}
              />
              <div className="flex justify-end gap-1">
                {marks.link && (
                  <button type="button" className="rounded px-2 py-0.5 text-xs hover:bg-accent" onClick={() => (setOpen(null), onLink(null))}>
                    移除链接
                  </button>
                )}
                <button type="submit" disabled={!url.trim()} className="rounded bg-primary px-2 py-0.5 text-xs text-primary-foreground disabled:opacity-50">
                  确定
                </button>
              </div>
            </form>,
          )}
      </div>
      <span className="mx-1 h-4 w-px bg-border" />
      <button
        type="button"
        title="项目符号"
        disabled={!para}
        className={btn(list === "bullet")}
        onClick={() => onParagraph({ list: list === "bullet" ? "none" : "bullet" }, list === "bullet" ? "取消列表" : "设为项目符号列表")}
      >
        <List />
      </button>
      <button
        type="button"
        title="编号"
        disabled={!para}
        className={btn(list === "number")}
        onClick={() => onParagraph({ list: list === "number" ? "none" : "number" }, list === "number" ? "取消列表" : "设为编号列表")}
      >
        <ListOrdered />
      </button>
      <span className="mx-1 h-4 w-px bg-border" />
      {(
        [
          ["left", AlignLeft, "左对齐"],
          ["center", AlignCenter, "居中"],
          ["right", AlignRight, "右对齐"],
          ["justify", AlignJustify, "两端对齐"],
        ] as const
      ).map(([a, Icon, label]) => (
        <button key={a} type="button" title={label} disabled={!para} className={btn(para?.align === a)} onClick={() => para?.align !== a && onParagraph({ align: a }, label)}>
          <Icon />
        </button>
      ))}
    </div>
  );
}
