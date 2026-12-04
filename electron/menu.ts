import { app, BrowserWindow, Menu, type MenuItemConstructorOptions, shell } from "electron";
import type { MenuCommand, SettingsPage } from "./bridge-types";
import { systemSummary } from "./diagnostics";
import { CREDITS_SHOP_URL, feedbackUrl, HELP_URL, OWLPIN_BILLING_URL, PRIVACY_URL } from "./links";
import { isStoreApp } from "./store-app";
import { checkNow } from "./updater";

/** Ask the focused window's renderer to open Settings (optionally on a page). */
function openSettings(page?: SettingsPage) {
  const win = BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0];
  if (!win) return;
  if (win.isMinimized()) win.restore();
  win.focus();
  win.webContents.send("settings:open", page);
}

/** 检查更新…: check now and show the outcome on the About page. */
function checkForUpdates() {
  checkNow();
  openSettings("about");
}

function sendEdit(cmd: "undo" | "redo") {
  (BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0])?.webContents.send("edit:command", cmd);
}

function sendCommand(cmd: MenuCommand) {
  (BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0])?.webContents.send("menu:command", cmd);
}

/** Native menu: Settings on ⌘, (Ctrl+, elsewhere) plus the standard Edit/View/Window roles. */
export function installMenu({ isDev, onExportDiagnostics }: { isDev: boolean; onExportDiagnostics: () => void }) {
  const isMac = process.platform === "darwin";
  const settingsItem: MenuItemConstructorOptions = { id: "settings", label: "设置…", accelerator: "CmdOrCtrl+,", click: () => openSettings() };
  const updateItem: MenuItemConstructorOptions = { id: "checkUpdates", label: "检查更新…", click: checkForUpdates };
  // The renderer decides what each does for the document shown (and says so when it can't).
  const fileItems: MenuItemConstructorOptions[] = [
    { label: "让 AI 新写一个文件", click: () => sendCommand("newDoc") },
    { label: "导入文件…", accelerator: "CmdOrCtrl+O", click: () => sendCommand("import") },
    { type: "separator" },
    { label: "保存到原文件", accelerator: "CmdOrCtrl+S", click: () => sendCommand("save") },
    { label: "另存为…", accelerator: "Shift+CmdOrCtrl+S", click: () => sendCommand("saveAs") },
    { type: "separator" },
    { label: "在外部程序中打开", accelerator: "Shift+CmdOrCtrl+O", click: () => sendCommand("openExternal") },
  ];

  const template: MenuItemConstructorOptions[] = [
    ...(isMac
      ? [
          {
            label: app.name,
            submenu: [
              { role: "about", label: `关于 ${app.name}` },
              updateItem,
              { type: "separator" },
              settingsItem,
              { type: "separator" },
              { role: "services", label: "服务" },
              { type: "separator" },
              { role: "hide", label: `隐藏 ${app.name}` },
              { role: "hideOthers", label: "隐藏其他" },
              { role: "unhide", label: "全部显示" },
              { type: "separator" },
              { role: "quit", label: `退出 ${app.name}` },
            ],
          } satisfies MenuItemConstructorOptions,
          { label: "文件", submenu: fileItems } satisfies MenuItemConstructorOptions,
        ]
      : [
          {
            label: "文件",
            submenu: [...fileItems, { type: "separator" }, settingsItem, ...(isStoreApp ? [] : [updateItem]), { type: "separator" }, { role: "quit", label: "退出" }],
          } satisfies MenuItemConstructorOptions,
        ]),
    {
      label: "编辑",
      submenu: [
        // The renderer routes these: text fields get native undo, the sheet gets draft undo.
        { label: "撤销", accelerator: "CmdOrCtrl+Z", click: () => sendEdit("undo") },
        { label: "重做", accelerator: isMac ? "Shift+Cmd+Z" : "Ctrl+Y", click: () => sendEdit("redo") },
        { type: "separator" },
        { role: "cut", label: "剪切" },
        { role: "copy", label: "复制" },
        { role: "paste", label: "粘贴" },
        { role: "selectAll", label: "全选" },
      ],
    },
    {
      // Stop (Esc) stays out of the menu: as a menu shortcut it would take the key from text fields.
      // The renderer handles it.
      label: "对话",
      submenu: [
        { label: "新会话", accelerator: "CmdOrCtrl+N", click: () => sendCommand("newSession") },
        { label: "输入消息", accelerator: "CmdOrCtrl+L", click: () => sendCommand("focusChat") },
        { label: "历史对话…", click: () => sendCommand("history") },
      ],
    },
    {
      label: "显示",
      submenu: [
        ...(isDev
          ? ([{ role: "reload", label: "重新加载" }, { role: "toggleDevTools", label: "开发者工具" }, { type: "separator" }] as MenuItemConstructorOptions[])
          : []),
        { label: "切换内联 / 并排对比", accelerator: "CmdOrCtrl+\\", click: () => sendCommand("toggleSplit") },
        { label: "放大 / 还原对比视图", accelerator: "Shift+CmdOrCtrl+F", click: () => sendCommand("toggleMaximize") },
        { type: "separator" },
        { role: "resetZoom", label: "实际大小" },
        { role: "zoomIn", label: "放大" },
        { role: "zoomOut", label: "缩小" },
        { type: "separator" },
        { role: "togglefullscreen", label: "全屏" },
      ],
    },
    {
      label: "窗口",
      submenu: [
        { role: "minimize", label: "最小化" },
        { role: "zoom", label: "缩放" },
        ...(isMac ? ([{ type: "separator" }, { role: "front", label: "前置全部窗口" }] as MenuItemConstructorOptions[]) : [{ role: "close", label: "关闭" } as MenuItemConstructorOptions]),
      ],
    },
    {
      role: "help",
      label: "帮助",
      submenu: [
        { id: "help", label: "帮助中心", click: () => void shell.openExternal(HELP_URL) },
        { id: "tour", label: "功能导览", click: () => sendCommand("tour") },
        { type: "separator" },
        { label: "充值积分…", click: () => void shell.openExternal(OWLPIN_BILLING_URL) },
        { label: "购买积分兑换码…", click: () => void shell.openExternal(CREDITS_SHOP_URL) },
        { type: "separator" },
        { label: "意见反馈…", click: () => void shell.openExternal(feedbackUrl(app.getVersion(), systemSummary())) },
        { label: "导出诊断信息…", click: onExportDiagnostics },
        { type: "separator" },
        { id: "privacy", label: "隐私政策与用户协议", click: () => void shell.openExternal(PRIVACY_URL) },
      ],
    },
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}
