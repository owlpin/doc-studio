// Sandboxed preload (bundled to CJS): the renderer's only door to the filesystem.
import { contextBridge, ipcRenderer, webUtils } from "electron";
import type { DocStudioBridge } from "./bridge-types";

const bridge: DocStudioBridge = {
  platform: process.platform,
  listDocs: () => ipcRenderer.invoke("docs:list"),
  importDialog: () => ipcRenderer.invoke("docs:importDialog"),
  importFiles: (files) => ipcRenderer.invoke("docs:importPaths", files.map((f) => webUtils.getPathForFile(f))),
  preview: (docId, sheet) => ipcRenderer.invoke("docs:preview", docId, sheet),
  rows: (docId, sheet, from, to) => ipcRenderer.invoke("docs:rows", docId, sheet, from, to),
  saveAs: (docId, sheet) => ipcRenderer.invoke("docs:saveAs", docId, sheet),
  removeDoc: (docId) => ipcRenderer.invoke("docs:remove", docId),
  recipes: {
    list: () => ipcRenderer.invoke("recipes:list"),
    save: (docId, name) => ipcRenderer.invoke("recipes:save", docId, name),
    apply: (docId, id, sheet) => ipcRenderer.invoke("recipes:apply", docId, id, sheet),
    remove: (id) => ipcRenderer.invoke("recipes:remove", id),
  },
  drafts: {
    apply: (docId, label, ops) => ipcRenderer.invoke("drafts:apply", docId, label, ops),
    undo: (docId) => ipcRenderer.invoke("drafts:undo", docId),
    redo: (docId) => ipcRenderer.invoke("drafts:redo", docId),
    accept: (docId) => ipcRenderer.invoke("drafts:accept", docId),
    reject: (docId, entryId) => ipcRenderer.invoke("drafts:reject", docId, entryId),
    discard: (docId) => ipcRenderer.invoke("drafts:discard", docId),
    commit: (docId, name) => ipcRenderer.invoke("drafts:commit", docId, name),
    summary: () => ipcRenderer.invoke("drafts:summary"),
    onChanged: (cb) => {
      const listener = (_e: unknown, docId: string) => cb(docId);
      ipcRenderer.on("drafts:changed", listener);
      return () => ipcRenderer.removeListener("drafts:changed", listener);
    },
  },
  onEditCommand: (cb) => {
    const listener = (_e: unknown, cmd: "undo" | "redo") => cb(cmd);
    ipcRenderer.on("edit:command", listener);
    return () => ipcRenderer.removeListener("edit:command", listener);
  },
  revealWorkspace: () => ipcRenderer.invoke("workspace:reveal"),
  onDocsChanged: (cb) => {
    const listener = () => cb();
    ipcRenderer.on("docs:changed", listener);
    return () => ipcRenderer.removeListener("docs:changed", listener);
  },
  onOpenSettings: (cb) => {
    const listener = () => cb();
    ipcRenderer.on("settings:open", listener);
    return () => ipcRenderer.removeListener("settings:open", listener);
  },
  getSettings: () => ipcRenderer.invoke("settings:get"),
  saveProvider: (id, patch, activate) => ipcRenderer.invoke("settings:saveProvider", id, patch, activate),
  testProvider: (id, patch) => ipcRenderer.invoke("settings:testProvider", id, patch),
  resetToPreset: () => ipcRenderer.invoke("settings:resetToPreset"),
};

contextBridge.exposeInMainWorld("docStudio", bridge);
