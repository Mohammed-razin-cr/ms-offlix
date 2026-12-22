/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { type ChildProcess, spawn } from "node:child_process";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { app } from "electron";

import { guardChildPipes, setProcessGuardLog } from "./process-guards";
import { quitUnderWay } from "../quit-state";
import { startVibeChecker, type VibeCheckerLaunch } from "./vibe-checker";
import { READY_MS, startCheckerFront, type CheckerChild } from "./vibe-checker-front";

export const CHECKER_PROCESS_FLAG = "--mrai-vibe-checker-process";






let stdoutGuarded = false;
function logLine(line: string): void {
  if (!stdoutGuarded) {
    stdoutGuarded = true;
    process.stdout.on("error", () => undefined);
  }
  if (!process.stdout.writable) return;
  try {
    process.stdout.write(`${line}\n`);
  } catch {
    /* closed */
  }
}

/** shared-runtime-browser.mjs NETWORK_LOCKDOWN_ARGS, for this whole process. */
export const CHECKER_PROCESS_SWITCHES: ReadonlyArray<readonly [string, string]> = Object.freeze([
  ["force-webrtc-ip-handling-policy", "disable_non_proxied_udp"],
  ["proxy-server", "http://127.0.0.1:9"],
  ["proxy-bypass-list", "<-loopback>"],
  ["host-resolver-rules", "MAP * ~NOTFOUND"],
] as const);

const ENV = {
  port: "MRAI_VIBE_CHECKER_PORT",
  token: "MRAI_VIBE_CHECKER_TOKEN",
  runtime: "MRAI_VIBE_CHECKER_RUNTIME",
  pyodide: "MRAI_VIBE_CHECKER_PYODIDE",
  parent: "MRAI_VIBE_CHECKER_PARENT_PID",
} as const;

/** The site checker's network rules, on this process; before the app is ready. */
export function applyCheckerProcessSwitches(): void {
  for (const [name, value] of CHECKER_PROCESS_SWITCHES) app.commandLine.appendSwitch(name, value);
}

/** This process is the checker: run it and nothing else. */
export function runVibeCheckerProcess(): void {
  applyCheckerProcessSwitches();
  const data = fs.mkdtempSync(path.join(os.tmpdir(), "mrai-vibe-checker-"));
  app.setPath("userData", data);
  app.setPath("sessionData", data);
  if (process.platform === "darwin") app.setActivationPolicy("prohibited");
  app.on("window-all-closed", () => undefined);
  app.on("will-quit", () => fs.rmSync(data, { recursive: true, force: true }));
  const parent = Number(process.env[ENV.parent]);
  if (Number.isInteger(parent) && parent > 0) {
    setInterval(() => {
      try {
        process.kill(parent, 0);
      } catch (error) {
        if ((error as NodeJS.ErrnoException)?.code === "ESRCH") app.quit();
      }
    }, 2_000).unref();
  }
  const port = Number(process.env[ENV.port]);
  const token = process.env[ENV.token] ?? "";
  void app.whenReady().then(async () => {
    try {
      setProcessGuardLog(path.join(app.getPath("logs"), "window-checker-errors.log"));
    } catch {
      // No logs folder: kept in memory (bounded); never a dialog.
    }
    const started =
      Number.isInteger(port) && port > 0 && /^[a-f0-9]{64}$/.test(token)
        ? await startVibeChecker({ vibePort: port, vibeToken: token }, process.env[ENV.runtime] || null, process.env[ENV.pyodide] || null)
        : null;
    if (!started) {
      app.exit(1);
      return;
    }
    console.log(`mrai-vibe-checker ready on 127.0.0.1:${port}`);
  });
}

/**
 * The checker for this launch, started when it is needed (./vibe-checker-front.ts): the shell holds
 * the launch's checker port, starts this process on the first check or prewarm with a port and
 * token of its own, passes each check on, and ends it after five minutes without one. Returns the
 * function that ends it and closes the port.
 */
export function startVibeCheckerProcess(
  launch: VibeCheckerLaunch,
  runtimeDir: string | null,
  pyodideDir: string | null,
  hooks: {
    /** Told each process as it starts (the launch's record of what it started: ./service-leftovers.ts). */
    readonly onStart?: (child: ChildProcess) => void;
    /** Ends a process and what it started (else a SIGTERM to it alone). */
    readonly endTree?: (child: ChildProcess) => void;
  } = {},
): () => void {
  if (!runtimeDir) {
    console.error("[classic] window checker: no closure in this build");
    return () => undefined;
  }
  const spawnChild = (port: number, token: string): CheckerChild => {
    // Not under a quit (an installer ending what runs from the app's folder, the
    // services' stop on its way): a checker started then would outlive the app.
    if (quitUnderWay()) throw new Error("quit-under-way");
    const keep = ["PATH", "HOME", "USERPROFILE", "SYSTEMROOT", "WINDIR", "TEMP", "TMP", "TMPDIR", "LANG", "LC_ALL", "APPDATA", "LOCALAPPDATA"];
    // Linux: Chromium needs the display server even for a window never shown.
    if (process.platform === "linux") keep.push("DISPLAY", "WAYLAND_DISPLAY", "XAUTHORITY", "XDG_RUNTIME_DIR", "XDG_SESSION_TYPE");
    const env: NodeJS.ProcessEnv = {};
    for (const key of keep) if (process.env[key]) env[key] = process.env[key];
    Object.assign(env, {
      [ENV.port]: String(port),
      [ENV.token]: token,
      [ENV.runtime]: runtimeDir,
      [ENV.pyodide]: pyodideDir ?? "",
      [ENV.parent]: String(process.pid),
      ...(process.env.MRAI_VIBE_CHECKER_DEBUG ? { MRAI_VIBE_CHECKER_DEBUG: "1" } : {}),
    });
    // A packed app's executable starts its own entry; an unpacked run is
    // Electron with the entry's path.
    const args = app.isPackaged ? [CHECKER_PROCESS_FLAG] : [process.argv[1], CHECKER_PROCESS_FLAG];
    // Linux: started without Chromium's sandbox (the AppImage's AppRun does
    // that where the system gives no user namespace), this app's own second
    // Electron must be too, or it aborts on the SUID helper it cannot use.
    if (process.platform === "linux" && app.commandLine.hasSwitch("no-sandbox")) args.push("--no-sandbox");
    const started: ChildProcess = spawn(process.execPath, args, { env, stdio: ["ignore", "pipe", "pipe"], windowsHide: true });
    hooks.onStart?.(started);
    // Its pipes may close under a quit, as may this process's own stdout
    // (./process-guards.ts): a forward that cannot be written is dropped.
    guardChildPipes(started, "window checker");
    let ended = false;
    const endedPromise = new Promise<void>((resolve) => {
      started.once("exit", (code, signal) => {
        ended = true;
        logLine(`[classic] window checker process ended (${code ?? signal})`);
        resolve();
      });
      started.once("error", () => {
        ended = true;
        resolve();
      });
    });
    const ready = new Promise<void>((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error("start-timeout")), READY_MS);
      timer.unref?.();
      const forward = (chunk: Buffer) => {
        for (const line of chunk.toString("utf8").split("\n")) {
          if (!line.trim()) continue;
          logLine(`[vibe-checker] ${line.slice(0, 500)}`);
          if (line.includes(`mrai-vibe-checker ready on 127.0.0.1:${port}`)) {
            clearTimeout(timer);
            resolve();
          }
        }
      };
      started.stdout?.on("data", forward);
      started.stderr?.on("data", forward);
      void endedPromise.then(() => {
        clearTimeout(timer);
        reject(new Error("ended-before-ready"));
      });
    });
    ready.catch(() => undefined);
    return {
      ready,
      ended: endedPromise,
      hasEnded: () => ended,
      signal: (name) => {
        try {
          // SIGTERM ends it with what it started (its Chromium's processes; on Windows the whole tree) when the
          // launch gives a way to (./service-leftovers.ts); SIGINT first and SIGKILL last go to it alone.
          if (name === "SIGTERM" && hooks.endTree) hooks.endTree(started);
          else started.kill(name);
        } catch {
          /* already gone */
        }
      },
    };
  };
  const front = startCheckerFront({ port: launch.vibePort, token: launch.vibeToken, spawnChild, log: logLine });
  void front.listening;
  return () => {
    void front.stop();
  };
}
