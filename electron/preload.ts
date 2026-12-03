// Sandboxed preload (bundled to CJS): the renderer's only door to the filesystem.
import { contextBridge, ipcRenderer, webUtils } from "electron";
import type { DocStudioBridge, ExternalImport, MenuCommand, UpdateState } from "./bridge-types";

const bridge: DocStudioBridge = {
  platform: process.platform,
  listDocs: () => ipcRenderer.invoke("docs:list"),
  importDialog: () => ipcRenderer.invoke("docs:importDialog"),
  referenceDialog: () => ipcRenderer.invoke("docs:referenceDialog"),
  importSamples: () => ipcRenderer.invoke("docs:importSamples"),
  importFiles: (files) => ipcRenderer.invoke("docs:importPaths", files.map((f) => webUtils.getPathForFile(f))),
  preview: (docId, sheet) => ipcRenderer.invoke("docs:preview", docId, sheet),
  rows: (docId, sheet, from, to) => ipcRenderer.invoke("docs:rows", docId, sheet, from, to),
  suggestions: (docId, sheet) => ipcRenderer.invoke("docs:suggestions", docId, sheet),
  compare: (spec, sheet) => ipcRenderer.invoke("docs:compare", spec, sheet),
  compareRows: (side, sheet, from, to) => ipcRenderer.invoke("docs:compareRows", side, sheet, from, to),
  saveAs: (docId, sheet) => ipcRenderer.invoke("docs:saveAs", docId, sheet),
  printReady: (error) => ipcRenderer.send("print:ready", error ?? null),
  removeDoc: (docId) => ipcRenderer.invoke("docs:remove", docId),
  openExternal: (docId) => ipcRenderer.invoke("docs:openExternal", docId),
  revealOriginal: (docId) => ipcRenderer.invoke("docs:revealOriginal", docId),
  relocate: (docId) => ipcRenderer.invoke("docs:relocate", docId),
  createBlank: (kind, name, dir) => ipcRenderer.invoke("docs:createBlank", kind, name, dir),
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
  drafts: {
    undo: (docId) => ipcRenderer.invoke("drafts:undo", docId),
    redo: (docId) => ipcRenderer.invoke("drafts:redo", docId),
    accept: (docId, expected) => ipcRenderer.invoke("drafts:accept", docId, expected),
    reject: (docId, entryId, blockId) => ipcRenderer.invoke("drafts:reject", docId, entryId, blockId),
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
  migrationNotice: () => ipcRenderer.invoke("app:migrationNotice"),
  files: {
    tree: () => ipcRenderer.invoke("fs:tree"),
    open: (p) => ipcRenderer.invoke("fs:open", p),
    rename: (p, name) => ipcRenderer.invoke("fs:rename", p, name),
    move: (p, dest) => ipcRenderer.invoke("fs:move", p, dest),
    mkdir: (parent, name) => ipcRenderer.invoke("fs:mkdir", parent, name),
    trash: (p) => ipcRenderer.invoke("fs:trash", p),
    duplicate: (p) => ipcRenderer.invoke("fs:duplicate", p),
    reveal: (p) => ipcRenderer.invoke("fs:reveal", p),
    onChanged: (cb) => {
      const listener = () => cb();
      ipcRenderer.on("fs:changed", listener);
      return () => ipcRenderer.removeListener("fs:changed", listener);
    },
  },
  revealFolder: () => ipcRenderer.invoke("folder:reveal"),
  chooseFolder: () => ipcRenderer.invoke("folder:choose"),
  openFolder: () => ipcRenderer.invoke("folder:open"),
  recentFolders: () => ipcRenderer.invoke("folder:recent"),
  switchFolder: (dir) => ipcRenderer.invoke("folder:switch", dir),
  forgetFolder: (dir) => ipcRenderer.invoke("folder:forget", dir),
  closeFolder: () => ipcRenderer.invoke("folder:close"),
  onRevealDoc: (cb) => {
    const listener = (_e: unknown, docId: string) => cb(docId);
    ipcRenderer.on("docs:reveal", listener);
    return () => ipcRenderer.removeListener("docs:reveal", listener);
  },
  onDocsChanged: (cb) => {
    const listener = () => cb();
    ipcRenderer.on("docs:changed", listener);
    return () => ipcRenderer.removeListener("docs:changed", listener);
  },
  onOpenSettings: (cb) => {
    const listener = (_e: unknown, page?: "about") => cb(page);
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
