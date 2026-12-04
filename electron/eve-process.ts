// Runs the built eve server as an Electron utility process, bound to loopback on
// a free port and guarded by a per-launch bearer token.
//
// We fork `.output/server/index.mjs` directly instead of `eve start`: the CLI
// re-spawns `process.execPath`, which inside a utility process is the Electron
// helper binary, not node. This mirrors what `eve start` does
// (eve/dist/src/internal/nitro/host/start-production-server.js).
import { app, utilityProcess, type UtilityProcess } from "electron";
import { randomBytes } from "node:crypto";
import { existsSync, mkdirSync } from "node:fs";
import { createServer, type AddressInfo } from "node:net";
import path from "node:path";
import { pipeToLog } from "./log";
import { childEnv } from "./security-policy";

export type EveServer = { baseUrl: string; token: string; stop: () => Promise<void> };

function freePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const srv = createServer();
    srv.unref();
    srv.on("error", reject);
    srv.listen(0, "127.0.0.1", () => {
      const { port } = srv.address() as AddressInfo;
      srv.close(() => resolve(port));
    });
  });
}

async function waitForHealth(baseUrl: string, child: UtilityProcess, timeoutMs = 60_000) {
  const deadline = Date.now() + timeoutMs;
  let exited = false;
  child.once("exit", () => (exited = true));
  let delay = 25; // poll quickly at first, backing off to 250ms
  while (Date.now() < deadline) {
    if (exited) throw new Error("eve server exited during startup");
    try {
      const res = await fetch(`${baseUrl}/eve/v1/health`);
      if (res.ok) return;
    } catch {
      /* not listening yet */
    }
    await new Promise((r) => setTimeout(r, delay));
    delay = Math.min(250, delay * 2);
  }
  throw new Error(`eve server not healthy after ${timeoutMs}ms`);
}

export async function startEve({
  projectRoot,
  cwd,
  env = {},
  onExit,
}: {
  projectRoot: string;
  cwd: string;
  env?: Record<string, string>;
  /** The server exited on its own after starting (a crash), with its exit code. */
  onExit?: (code: number) => void;
}): Promise<EveServer> {
  const entry = path.join(projectRoot, ".output", "server", "index.mjs");
  if (!existsSync(entry)) throw new Error(`eve build output missing: ${entry} (run \`npm run build\`)`);

  mkdirSync(cwd, { recursive: true });
  const port = await freePort();
  const token = randomBytes(32).toString("hex");
  const host = "127.0.0.1";
  const child = utilityProcess.fork(entry, [], {
    cwd, // workflow state lives under <cwd>/.eve
    serviceName: "doc-studio-eve",
    // Output goes to eve.log (and still to the terminal in development).
    stdio: "pipe",
    // Packaged: without dev switches (EVE_DEV, VERCEL*, NODE_OPTIONS, DOC_STUDIO_* overrides) from the shell.
    env: {
      ...childEnv(process.env, env, app.isPackaged),
      DOC_STUDIO_TOKEN: token,
      HOST: host,
      NITRO_HOST: host,
      PORT: String(port),
      NITRO_PORT: String(port),
    },
  });

  const echo = !app.isPackaged;
  pipeToLog(child.stdout, "eve", "eve", "info", echo ? process.stdout : undefined);
  pipeToLog(child.stderr, "eve", "eve", "error", echo ? process.stderr : undefined);
  child.once("exit", (code) => console.log(`[doc-studio] eve server exited (code ${code})`));

  const baseUrl = `http://${host}:${port}`;
  try {
    await waitForHealth(baseUrl, child);
  } catch (error) {
    child.kill();
    throw error;
  }
  let stopping = false;
  child.once("exit", (code) => {
    if (!stopping) onExit?.(code);
  });
  return {
    baseUrl,
    token,
    stop: () =>
      new Promise<void>((resolve) => {
        stopping = true;
        if (child.pid === undefined) return resolve();
        child.once("exit", () => resolve());
        child.kill();
      }),
  };
}
