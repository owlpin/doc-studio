// Sandboxed preload (bundled to CJS): the renderer's only door to the filesystem.
import { contextBridge, ipcRenderer, webUtils } from "electron";
import type { DocStudioBridge, ExternalImport, MenuCommand, SettingsPage, UpdateState } from "./bridge-types";

const bridge: DocStudioBridge = {
  platform: process.platform,
  listDocs: () => ipcRenderer.invoke("docs:list"),
  importDialog: () => ipcRenderer.invoke("docs:importDialog"),
  referenceDialog: () => ipcRenderer.invoke("docs:referenceDialog"),
  importSamples: () => ipcRenderer.invoke("docs:importSamples"),
  importFiles: (files) => ipcRenderer.invoke("docs:importPaths", files.map((f) => webUtils.getPathForFile(f))),
  preview: (docId, sheet) => ipcRenderer.invoke("docs:preview", docId, sheet),
  rows: (docId, sheet, from, to) => ipcRenderer.invoke("docs:rows", docId, sheet, from, to),
  find: (docId, sheet, query, opts) => ipcRenderer.invoke("docs:find", docId, sheet, query, opts),
  filterValues: (docId, sheet, col) => ipcRenderer.invoke("docs:filterValues", docId, sheet, col),
  suggestions: (docId, sheet) => ipcRenderer.invoke("docs:suggestions", docId, sheet),
  compare: (spec, sheet) => ipcRenderer.invoke("docs:compare", spec, sheet),
  compareRows: (side, sheet, from, to) => ipcRenderer.invoke("docs:compareRows", side, sheet, from, to),
  saveAs: (docId, sheet) => ipcRenderer.invoke("docs:saveAs", docId, sheet),
  printReady: (error) => ipcRenderer.send("print:ready", error ?? null),
  removeDoc: (docId) => ipcRenderer.invoke("docs:remove", docId),
  detachDoc: (docId) => ipcRenderer.invoke("docs:detach", docId),
  openExternal: (docId) => ipcRenderer.invoke("docs:openExternal", docId),
  revealOriginal: (docId) => ipcRenderer.invoke("docs:revealOriginal", docId),
  relocate: (docId) => ipcRenderer.invoke("docs:relocate", docId),
  saveToOriginal: (docId, force) => ipcRenderer.invoke("docs:saveToOriginal", docId, force === true),
  pullOriginal: (docId) => ipcRenderer.invoke("docs:pullOriginal", docId),
  onOriginalPulled: (cb) => {
    const listener = (_e: unknown, docId: string) => cb(docId);
    ipcRenderer.on("docs:originalPulled", listener);
    return () => ipcRenderer.removeListener("docs:originalPulled", listener);
  },
  clientApp: (docId) => ipcRenderer.invoke("docs:clientApp", docId),
  onExternalImported: (cb) => {
    const listener = (_e: unknown, info: ExternalImport) => cb(info);
    ipcRenderer.on("docs:externalImported", listener);
    return () => ipcRenderer.removeListener("docs:externalImported", listener);
  },
  onExternalError: (cb) => {
    const listener = (_e: unknown, message: string) => cb(message);
    ipcRenderer.on("docs:externalError", listener);
    return () => ipcRenderer.removeListener("docs:externalError", listener);
  },
  onDocFileChanged: (cb) => {
    const listener = (_e: unknown, docId: string) => cb(docId);
    ipcRenderer.on("docs:fileChanged", listener);
    return () => ipcRenderer.removeListener("docs:fileChanged", listener);
  },
  drafts: {
    apply: (docId, label, ops, gen) => ipcRenderer.invoke("drafts:apply", docId, label, ops, gen),
    undo: (docId) => ipcRenderer.invoke("drafts:undo", docId),
    redo: (docId) => ipcRenderer.invoke("drafts:redo", docId),
    restoreBackup: (docId, backupId) => ipcRenderer.invoke("drafts:restoreBackup", docId, backupId),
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
  onMenuCommand: (cb) => {
    const listener = (_e: unknown, cmd: MenuCommand) => cb(cmd);
    ipcRenderer.on("menu:command", listener);
    return () => ipcRenderer.removeListener("menu:command", listener);
  },
  revealWorkspace: () => ipcRenderer.invoke("workspace:reveal"),
  exportDiagnostics: () => ipcRenderer.invoke("diagnostics:export"),
  revealLogs: () => ipcRenderer.invoke("logs:reveal"),
  onDocsChanged: (cb) => {
    const listener = () => cb();
    ipcRenderer.on("docs:changed", listener);
    return () => ipcRenderer.removeListener("docs:changed", listener);
  },
  onOpenSettings: (cb) => {
    const listener = (_e: unknown, page?: SettingsPage) => cb(page);
    ipcRenderer.on("settings:open", listener);
    return () => ipcRenderer.removeListener("settings:open", listener);
  },
  updates: {
    getState: () => ipcRenderer.invoke("update:getState"),
    check: () => ipcRenderer.invoke("update:check"),
    install: () => ipcRenderer.invoke("update:install"),
    onState: (cb) => {
      const listener = (_e: unknown, state: UpdateState) => cb(state);
      ipcRenderer.on("update:state", listener);
      return () => ipcRenderer.removeListener("update:state", listener);
    },
  },
  getSettings: () => ipcRenderer.invoke("settings:get"),
  signIn: (id) => ipcRenderer.invoke("settings:signIn", id),
  signInStatus: (id) => ipcRenderer.invoke("settings:signInStatus", id),
  cancelSignIn: (id) => ipcRenderer.invoke("settings:cancelSignIn", id),
  signOut: (id) => ipcRenderer.invoke("settings:signOut", id),
  listModels: (id, fresh) => ipcRenderer.invoke("settings:listModels", id, fresh),
  setActive: (id, model) => ipcRenderer.invoke("settings:setActive", id, model),
  testSubscription: (id, model) => ipcRenderer.invoke("settings:testSubscription", id, model),
  usage: (id) => ipcRenderer.invoke("settings:usage", id),
  apiSave: (input, key) => ipcRenderer.invoke("settings:apiSave", input, key),
  apiRemove: (id) => ipcRenderer.invoke("settings:apiRemove", id),
  apiModels: (query) => ipcRenderer.invoke("settings:apiModels", query),
  owlpin: {
    logout: () => ipcRenderer.invoke("owlpin:logout"),
    balance: () => ipcRenderer.invoke("owlpin:balance"),
  },
};

contextBridge.exposeInMainWorld("docStudio", bridge);
