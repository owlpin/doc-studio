import { X } from "lucide-react";
import { type CSSProperties, useCallback, useEffect, useLayoutEffect, useState } from "react";
import { Button } from "@/components/ui/button";
import { MOD } from "@/lib/keys";

type Side = "right" | "left" | "top" | "bottom";

type Step = {
  /** `data-tour` of the element to highlight; the first one found is used (none: the card is centered). */
  targets: string[];
  side: Side;
  title: string;
  body: string;
};

const STEPS: Step[] = [
  {
    targets: ["docs-actions"],
    side: "right",
    title: "打开或新建文档",
    body: `左侧就是你的文件夹（默认在「文稿 / Doc Studio」），里面的 Excel / CSV / Word 点一下就能打开。也可以点这里打开电脑上其他位置的文件（${MOD}O），或者把文件拖进窗口，它们列在下方「单独打开的文件」里；要打开整个文件夹，用「打开文件夹…」。新建的文档和 AI 生成的文件都会存到文件夹里。`,
  },
  {
    targets: ["doc-list"],
    side: "right",
    title: "每次修改都有记录",
    body: "AI 的每次修改都会自动保存，并记进这个文档的历史，可以随时逐条对比、撤销或恢复。想另外留一份，点右上角「另存为」存到电脑上。",
  },
  {
    targets: ["chat-input"],
    side: "top",
    title: "直接说要做什么",
    body: `比如「按月统计销量并画图」「润色全文」。输入 @ 可以引用其他文档；在右侧选中一片单元格或一段文字，按 ${MOD}L 就能针对它提问。`,
  },
  {
    targets: ["preview-toolbar", "preview"],
    side: "bottom",
    title: "查看 AI 的修改",
    body: `AI 的修改直接生效并自动保存，不满意按撤销（${MOD}Z）。点「历史」能看到每次改了什么；要把文件存到电脑上，点右上角「另存为」。也能用 Excel / WPS / Word 打开继续编辑。`,
  },
  {
    targets: ["settings"],
    side: "right",
    title: "账号与积分",
    body: "登录、切换模型、查看积分都在设置里。想再看一遍导览，可以在菜单「帮助 → 功能导览」打开。",
  },
];

const CARD_WIDTH = 320;
const GAP = 12;
const PAD = 6;
const MARGIN = 16;

function findTarget(step: Step): DOMRect | null {
  for (const t of step.targets) {
    const r = document.querySelector(`[data-tour="${t}"]`)?.getBoundingClientRect();
    if (r && r.width > 0 && r.height > 0) return r;
  }
  return null;
}

/** Where the card goes beside `r`, kept inside the window. */
function cardStyle(r: DOMRect | null, side: Side): CSSProperties {
  const w = window.innerWidth;
  const h = window.innerHeight;
  if (!r) return { left: (w - CARD_WIDTH) / 2, top: h / 3 };
  const clampX = (x: number) => Math.max(MARGIN, Math.min(x, w - CARD_WIDTH - MARGIN));
  const clampY = (y: number) => Math.max(MARGIN, Math.min(y, h - 240));
  // Not enough room on the asked side: the opposite one.
  if (side === "right" && r.right + PAD + GAP + CARD_WIDTH > w - MARGIN) side = "left";
  if (side === "left" && r.left - PAD - GAP - CARD_WIDTH < MARGIN) side = "right";
  switch (side) {
    case "right":
      return { left: clampX(r.right + PAD + GAP), top: clampY(r.top) };
    case "left":
      return { left: clampX(r.left - PAD - GAP - CARD_WIDTH), top: clampY(r.top) };
    case "top":
      return { left: clampX(r.left), bottom: Math.max(MARGIN, h - r.top + PAD + GAP) };
    case "bottom": {
      // Right-hand targets: align the card's right edge with theirs.
      const left = r.left + r.width / 2 > w / 2 ? r.right - CARD_WIDTH : r.left;
      return { left: clampX(left), top: clampY(r.bottom + PAD + GAP) };
    }
  }
}

/** A highlighted walk through the main areas of the window. */
export function Tour({ onClose }: { onClose: () => void }) {
  const [index, setIndex] = useState(0);
  const [rect, setRect] = useState<DOMRect | null>(null);
  const step = STEPS[index]!;
  const last = index === STEPS.length - 1;

  const measure = useCallback(() => {
    setRect((prev) => {
      const next = findTarget(step);
      if (prev && next && prev.x === next.x && prev.y === next.y && prev.width === next.width && prev.height === next.height) return prev;
      return next;
    });
  }, [step]);

  useLayoutEffect(measure, [measure]);
  useEffect(() => {
    // Panels resize and documents open under the tour: follow the target.
    window.addEventListener("resize", measure);
    const timer = setInterval(measure, 300);
    return () => {
      window.removeEventListener("resize", measure);
      clearInterval(timer);
    };
  }, [measure]);

  const next = useCallback(() => (last ? onClose() : setIndex((i) => i + 1)), [last, onClose]);
  const prev = useCallback(() => setIndex((i) => Math.max(0, i - 1)), []);

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.isComposing) return;
      if (e.key === "Escape") onClose();
      else if (e.key === "ArrowRight" || e.key === "Enter") next();
      else if (e.key === "ArrowLeft") prev();
      else return;
      e.preventDefault();
      e.stopPropagation();
    };
    // Capture: ahead of the app's own shortcuts.
    window.addEventListener("keydown", onKey, true);
    return () => window.removeEventListener("keydown", onKey, true);
  }, [next, prev, onClose]);

  return (
    // Blocks the app underneath until the tour ends.
    <div className="fixed inset-0 z-[60]">
      {rect ? (
        <div
          className="pointer-events-none absolute rounded-lg ring-2 ring-primary transition-all duration-200"
          style={{
            left: rect.left - PAD,
            top: rect.top - PAD,
            width: rect.width + PAD * 2,
            height: rect.height + PAD * 2,
            boxShadow: "0 0 0 9999px rgb(0 0 0 / 0.45)",
          }}
        />
      ) : (
        <div className="absolute inset-0 bg-black/45" />
      )}
      <div
        role="dialog"
        aria-modal="true"
        aria-label={step.title}
        className="absolute flex flex-col gap-2 rounded-xl border bg-popover p-4 text-popover-foreground shadow-xl transition-all duration-200"
        style={{ width: CARD_WIDTH, ...cardStyle(rect, step.side) }}
      >
        <div className="flex items-start gap-2">
          <div className="min-w-0 flex-1 text-sm font-semibold">{step.title}</div>
          <button type="button" aria-label="结束导览" className="-mt-1 -mr-1 rounded p-1 text-muted-foreground hover:bg-accent" onClick={onClose}>
            <X className="size-4" />
          </button>
        </div>
        <p className="text-sm text-muted-foreground">{step.body}</p>
        <div className="mt-1 flex items-center gap-2">
          <span className="text-xs text-muted-foreground tabular-nums">
            {index + 1} / {STEPS.length}
          </span>
          <div className="ml-auto flex gap-1.5">
            {index > 0 && (
              <Button size="sm" variant="ghost" onClick={prev}>
                上一步
              </Button>
            )}
            <Button size="sm" onClick={next} autoFocus>
              {last ? "开始使用" : "下一步"}
            </Button>
          </div>
        </div>
      </div>
    </div>
  );
}
