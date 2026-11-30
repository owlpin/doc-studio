// Preload of the hidden PDF print window (bundled to CJS): only what PrintView needs. The main process
// answers `print:preview` with the one document this window was opened to print, whatever it asks for.
import { contextBridge, ipcRenderer } from "electron";
import type { DocStudioBridge } from "./bridge-types";

const bridge: Pick<DocStudioBridge, "platform" | "preview" | "printReady"> = {
  platform: process.platform,
  preview: () => ipcRenderer.invoke("print:preview"),
  printReady: (error) => ipcRenderer.send("print:ready", error ?? null),
};

contextBridge.exposeInMainWorld("docStudio", bridge);
