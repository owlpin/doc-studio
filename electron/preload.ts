// Sandboxed preload (bundled to CJS): the renderer's only door to the filesystem.
import { contextBridge, ipcRenderer, webUtils } from "electron";
import type { DocStudioBridge } from "./bridge-types";

const bridge: DocStudioBridge = {
  platform: process.platform,
  listDocs: () => ipcRenderer.invoke("docs:list"),
  importDialog: () => ipcRenderer.invoke("docs:importDialog"),
  importFiles: (files) => ipcRenderer.invoke("docs:importPaths", files.map((f) => webUtils.getPathForFile(f))),
  preview: (docId, sheet) => ipcRenderer.invoke("docs:preview", docId, sheet),
  saveAs: (docId, sheet) => ipcRenderer.invoke("docs:saveAs", docId, sheet),
  removeDoc: (docId) => ipcRenderer.invoke("docs:remove", docId),
  revealWorkspace: () => ipcRenderer.invoke("workspace:reveal"),
  onDocsChanged: (cb) => {
    const listener = () => cb();
    ipcRenderer.on("docs:changed", listener);
    return () => ipcRenderer.removeListener("docs:changed", listener);
  },
  getSettings: () => ipcRenderer.invoke("settings:get"),
  saveSettings: (patch) => ipcRenderer.invoke("settings:save", patch),
};

contextBridge.exposeInMainWorld("docStudio", bridge);
