// Local log files, kept for troubleshooting (exported with 导出诊断信息, never sent anywhere by the app).
// main.log: this process's console plus the renderer's warnings/errors; eve.log: the eve server's output.
// Each file rolls over at MAX_BYTES to <name>.old.log (one old file kept). Lines are redacted (redact.ts).
import { app } from "electron";
import { appendFileSync, existsSync, mkdirSync, renameSync, statSync } from "node:fs";
import path from "node:path";
import { format } from "node:util";
import { formatLine } from "./redact";

const MAX_BYTES = 2 * 1024 * 1024;
/** Check the size every this many writes (and on the first one), not on every line. */
const CHECK_EVERY = 200;

export type LogFile = "main" | "eve";

let dir: string | null = null;
const writes: Record<LogFile, number> = { main: 0, eve: 0 };

/** The log folder: ~/Library/Logs/Doc Studio on macOS, %APPDATA%\Doc Studio\logs on Windows. */
export function logDir(): string {
  dir ??= app.getPath("logs");
  return dir;
}

export function logPath(file: LogFile): string {
  return path.join(logDir(), `${file}.log`);
}

function roll(file: LogFile) {
  const p = logPath(file);
  try {
    if (existsSync(p) && statSync(p).size > MAX_BYTES) renameSync(p, path.join(logDir(), `${file}.old.log`));
  } catch {
    // keep writing to the current file
  }
}

/** Appends one line. Never throws: logging must not break the app. */
export function writeLog(file: LogFile, source: string, level: string, message: string) {
  try {
    if (writes[file]++ % CHECK_EVERY === 0) {
      mkdirSync(logDir(), { recursive: true });
      roll(file);
    }
    appendFileSync(logPath(file), formatLine(source, level, message));
  } catch {
    // disk full, permissions: nothing to do
  }
}

let installed = false;

/** Mirror this process's console into main.log (the terminal still gets everything in development). */
export function installConsoleLog() {
  if (installed) return;
  installed = true;
  for (const level of ["log", "info", "warn", "error"] as const) {
    const original = console[level].bind(console);
    console[level] = (...args: unknown[]) => {
      original(...args);
      writeLog("main", "main", level === "log" ? "info" : level, format(...args));
    };
  }
  writeLog("main", "main", "info", `—— Doc Studio ${app.getVersion()} started (${process.platform} ${process.arch}, Electron ${process.versions.electron}) ——`);
}

/** Line-buffers a child's output stream into a log file. */
export function pipeToLog(stream: NodeJS.ReadableStream | null | undefined, file: LogFile, source: string, level: string, echo?: NodeJS.WritableStream) {
  if (!stream) return;
  let buf = "";
  stream.setEncoding?.("utf8");
  stream.on("data", (chunk: string | Buffer) => {
    const text = String(chunk);
    echo?.write(text);
    buf += text;
    const lines = buf.split(/\r?\n/);
    buf = lines.pop() ?? "";
    for (const line of lines) if (line.trim()) writeLog(file, source, level, line);
    // A very long unterminated line: write what we have.
    if (buf.length > 16_000) {
      writeLog(file, source, level, buf);
      buf = "";
    }
  });
  stream.on("end", () => {
    if (buf.trim()) writeLog(file, source, level, buf);
    buf = "";
  });
}
