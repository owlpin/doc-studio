import { app, BrowserWindow, Menu, type MenuItemConstructorOptions } from "electron";
import type { MenuCommand } from "./bridge-types";

/** Ask the focused window's renderer to open Settings. */
function openSettings() {
  const win = BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0];
  if (!win) return;
  if (win.isMinimized()) win.restore();
  win.focus();
  win.webContents.send("settings:open");
}

function sendEdit(cmd: "undo" | "redo") {
  (BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0])?.webContents.send("edit:command", cmd);
}

function sendCommand(cmd: MenuCommand) {
  (BrowserWindow.getFocusedWindow() ?? BrowserWindow.getAllWindows()[0])?.webContents.send("menu:command", cmd);
}

/** Native menu: Settings on ⌘, (Ctrl+, elsewhere) plus the standard Edit/View/Window roles. */
export function installMenu({ isDev }: { isDev: boolean }) {
  const isMac = process.platform === "darwin";
  const settingsItem: MenuItemConstructorOptions = { id: "settings", label: "设置…", accelerator: "CmdOrCtrl+,", click: openSettings };
  // The renderer decides what each does for the document shown (and says so when it can't).
  const saveItems: MenuItemConstructorOptions[] = [
    { label: "保存为新版本", accelerator: "CmdOrCtrl+S", click: () => sendCommand("save") },
    { label: "另存为…", accelerator: "Shift+CmdOrCtrl+S", click: () => sendCommand("saveAs") },
  ];

  const template: MenuItemConstructorOptions[] = [
    ...(isMac
      ? [
          {
            label: app.name,
            submenu: [
              { role: "about", label: `关于 ${app.name}` },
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
          { label: "文件", submenu: saveItems } satisfies MenuItemConstructorOptions,
        ]
      : [
          {
            label: "文件",
            submenu: [...saveItems, { type: "separator" }, settingsItem, { type: "separator" }, { role: "quit", label: "退出" }],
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
      // Accept (⌘↩), reject (⌘⌫) and stop (Esc) stay out of the menu: as menu shortcuts they would
      // take those keys from text fields. The renderer handles them.
      label: "对话",
      submenu: [
        { label: "新会话", accelerator: "CmdOrCtrl+N", click: () => sendCommand("newSession") },
        { label: "输入消息", accelerator: "CmdOrCtrl+L", click: () => sendCommand("focusChat") },
      ],
    },
    {
      label: "显示",
      submenu: [
        ...(isDev
          ? ([{ role: "reload", label: "重新加载" }, { role: "toggleDevTools", label: "开发者工具" }, { type: "separator" }] as MenuItemConstructorOptions[])
          : []),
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
  ];

  Menu.setApplicationMenu(Menu.buildFromTemplate(template));
}
