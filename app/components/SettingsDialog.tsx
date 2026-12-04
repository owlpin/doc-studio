import { Bot, Info, ShieldCheck, type LucideIcon } from "lucide-react";
import { useCallback, useEffect, useState } from "react";
import { Dialog, DialogContent, DialogDescription, DialogTitle } from "@/components/ui/dialog";
import { Tabs, TabsContent, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { bridge, type SettingsView } from "@/lib/bridge";
import { cn } from "@/lib/utils";
import { AboutPage } from "./settings/AboutPage";
import { ModelPage } from "./settings/ModelPage";
import { PrivacyPage } from "./settings/PrivacyPage";
import { type SettingsTab, useOwlpinBalance } from "./settings/shared";

export type { SettingsTab };

const TABS: { id: SettingsTab; label: string; icon: LucideIcon }[] = [
  { id: "model", label: "模型", icon: Bot },
  { id: "about", label: "关于", icon: Info },
  { id: "privacy", label: "隐私与协议", icon: ShieldCheck },
];

export function SettingsDialog({
  open,
  onOpenChange,
  initialTab = "model",
}: {
  open: boolean;
  onOpenChange: (v: boolean) => void;
  initialTab?: SettingsTab;
}) {
  const [view, setView] = useState<SettingsView | null>(null);
  const [tab, setTabState] = useState<SettingsTab>(initialTab);
  // Pages mount on first visit and then stay mounted (hidden), so switching keeps sign-in polls and loaded lists.
  const [visited, setVisited] = useState<Set<SettingsTab>>(() => new Set([initialTab]));
  const setTab = useCallback((t: SettingsTab) => {
    setTabState(t);
    setVisited((s) => (s.has(t) ? s : new Set(s).add(t)));
  }, []);
  const balance = useOwlpinBalance(view);

  const reload = useCallback(async () => {
    if (bridge) setView(await bridge.getSettings());
  }, []);
  const onChanged = useCallback((v?: SettingsView) => (v ? setView(v) : void reload()), [reload]);

  useEffect(() => {
    if (!open) return;
    setTabState(initialTab);
    setVisited(new Set([initialTab]));
    void reload();
  }, [open, initialTab, reload]);

  const description: Record<SettingsTab, React.ReactNode> = {
    model: "选择对话使用的模型来源，同一时间只用其中一个。",
    about: "版本、更新、反馈与本机数据位置。",
    privacy: "你的文件和数据去了哪里，以及使用 Doc Studio 的约定。",
  };

  return (
    <Dialog open={open} onOpenChange={onOpenChange}>
      <DialogContent
        className="flex h-[min(600px,80vh)] gap-0 overflow-hidden p-0 sm:max-w-3xl"
        // Don't land focus (and its ring) on the first menu item when the dialog opens.
        onOpenAutoFocus={(e) => e.preventDefault()}
      >
        <Tabs
          value={tab}
          onValueChange={(v) => setTab(v as SettingsTab)}
          orientation="vertical"
          className="min-h-0 w-full flex-1 gap-0"
        >
          <nav className="flex w-40 shrink-0 flex-col border-r bg-muted/30 px-2 py-4">
            <DialogTitle className="px-2 pb-3 text-base">设置</DialogTitle>
            <TabsList variant="line" className="w-full gap-0.5 p-0">
              {TABS.map(({ id, label, icon: Icon }) => (
                <TabsTrigger
                  key={id}
                  value={id}
                  className={cn(
                    "h-8 flex-none px-2 font-normal after:hidden hover:bg-muted data-[state=active]:bg-accent! data-[state=active]:font-medium",
                    id === "about" && "mt-2",
                  )}
                >
                  <Icon /> {label}
                </TabsTrigger>
              ))}
            </TabsList>
          </nav>

          {TABS.map(({ id, label }) => (
            <TabsContent key={id} value={id} forceMount className="flex min-w-0 flex-col data-[state=inactive]:hidden">
              <div className="border-b py-4 pr-12 pl-6">
                <div className="font-semibold">{label}</div>
                {tab === id && (
                  <DialogDescription className="mt-1 break-words">{description[id]}</DialogDescription>
                )}
              </div>
              <div className="min-h-0 flex-1 space-y-4 overflow-y-auto px-6 py-5">
                {!bridge ? (
                  <p className="text-sm text-muted-foreground">请在 Doc Studio 桌面应用中修改设置。</p>
                ) : !view || !visited.has(id) ? (
                  <p className="text-sm text-muted-foreground">加载中…</p>
                ) : id === "model" ? (
                  <ModelPage view={view} balance={balance} onChanged={onChanged} />
                ) : id === "about" ? (
                  <AboutPage view={view} />
                ) : (
                  <PrivacyPage />
                )}
              </div>
            </TabsContent>
          ))}
        </Tabs>
      </DialogContent>
    </Dialog>
  );
}
