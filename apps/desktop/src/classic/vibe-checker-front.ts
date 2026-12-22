/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The window checker, started when it is needed (vibe sandbox phase 2).
 *
 * The checker is a second Electron (./vibe-checker-process.ts), some 170 MB while it runs. It used to
 * start with the app and stay. Now the shell holds the checker's port itself, a small loopback HTTP
 * front that answers the launch's token only, and starts the checker on the first check (or on a
 * prewarm, `POST /v1/prewarm`, which the API sends when an AI run starts or a window opens). Each
 * check is passed on to the checker on a port and token of its own; a checker that had no check for
 * `idleMs` (5 minutes) is ended: SIGINT, then SIGTERM after 100 ms, then SIGKILL after 400 ms more.
 * The next check starts it again. The API's side (app/services/desktop_vibe_checker.py) is unchanged
 * but for the prewarm: it still talks to one port with one token.
 *
 * Electron-free, so its tests run under plain Node (test/vibe-checker-front.test.mjs).
 */

import { randomBytes, timingSafeEqual } from "node:crypto";
import http from "node:http";
import net from "node:net";

export const IDLE_MS = 5 * 60_000;
export const READY_MS = 30_000;
/** SIGINT, then SIGTERM after this, then SIGKILL after STOP_KILL_MS more. */
export const STOP_TERM_MS = 100;
export const STOP_KILL_MS = 400;

export interface CheckerChild {
  /** Resolves when the checker says it is listening; rejects when it ends first or does not say so in time. */
  readonly ready: Promise<void>;
  /** Resolves when the process has ended. */
  readonly ended: Promise<void>;
  hasEnded(): boolean;
  signal(name: NodeJS.Signals): void;
}

export interface CheckerFrontOptions {
  readonly port: number;
  readonly token: string;
  /** Starts the checker on its own port and token. */
  spawnChild(port: number, token: string): CheckerChild;
  readonly idleMs?: number;
  readonly log?: (line: string) => void;
}

export interface CheckerFront {
  /** Resolves true once the front listens on the launch's port, false when it cannot. */
  readonly listening: Promise<boolean>;
  /** Starts the checker if it is not running (a check is likely soon). */
  prewarm(): void;
  running(): boolean;
  /** Ends the checker (if running) and closes the port. */
  stop(): Promise<void>;
}

function sameSecret(given: string, expected: string): boolean {
  const a = Buffer.from(given);
  const b = Buffer.from(expected);
  return a.length === b.length && timingSafeEqual(a, b);
}

const sleep = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms).unref?.());

/** A free loopback port, by asking the system for one. */
export function freePort(): Promise<number> {
  return new Promise((resolve, reject) => {
    const probe = net.createServer();
    probe.once("error", reject);
    probe.listen(0, "127.0.0.1", () => {
      const address = probe.address();
      const port = typeof address === "object" && address ? address.port : 0;
      probe.close(() => (port ? resolve(port) : reject(new Error("no port"))));
    });
  });
}

/** End a checker: SIGINT, SIGTERM after 100 ms, SIGKILL after 400 ms more (Windows: at once). */
export async function endChild(child: CheckerChild, platform: NodeJS.Platform = process.platform): Promise<void> {
  if (child.hasEnded()) return;
  if (platform === "win32") {
    child.signal("SIGTERM");
    await child.ended;
    return;
  }
  const steps: Array<[NodeJS.Signals, number]> = [["SIGINT", STOP_TERM_MS], ["SIGTERM", STOP_KILL_MS], ["SIGKILL", 0]];
  for (const [name, wait] of steps) {
    if (child.hasEnded()) return;
    child.signal(name);
    if (wait === 0) break;
    await Promise.race([child.ended, sleep(wait)]);
  }
  await child.ended;
}

export function startCheckerFront(options: CheckerFrontOptions): CheckerFront {
  const idleMs = options.idleMs ?? IDLE_MS;
  const log = options.log ?? ((line: string) => console.log(line));
  let child: CheckerChild | null = null;
  let childPort = 0;
  let childToken = "";
  let starting: Promise<void> | null = null;
  let inFlight = 0;
  let lastActive = Date.now();
  let stopped = false;

  const ensure = (): Promise<void> => {
    if (stopped) return Promise.reject(new Error("stopped"));
    if (child && !child.hasEnded() && !starting) return Promise.resolve();
    if (starting) return starting;
    lastActive = Date.now();
    const begun = Date.now();
    starting = (async () => {
      const port = await freePort();
      const token = randomBytes(32).toString("hex");
      const started = options.spawnChild(port, token);
      child = started;
      childPort = port;
      childToken = token;
      void started.ended.then(() => {
        if (child === started) child = null;
      });
      try {
        await started.ready;
      } catch (error) {
        void endChild(started);
        if (child === started) child = null;
        throw error;
      }
      log(`[vibe-checker] started on demand in ${Date.now() - begun} ms`);
    })().finally(() => {
      starting = null;
    });
    return starting;
  };

  const idleTimer = setInterval(() => {
    const current = child;
    if (!current || starting || inFlight > 0 || Date.now() - lastActive < idleMs) return;
    child = null;
    log(`[vibe-checker] ended after ${Math.round((Date.now() - lastActive) / 1000)} s without a check`);
    void endChild(current);
  }, Math.max(50, Math.min(30_000, Math.floor(idleMs / 5))));
  idleTimer.unref?.();

  const server = http.createServer((req, res) => {
    const auth = req.headers.authorization ?? "";
    const known = req.method === "POST" && (req.url === "/v1/check" || req.url === "/v1/prewarm");
    if (
      !known ||
      req.headers.host !== `127.0.0.1:${options.port}` ||
      req.headers.origin !== undefined ||
      !auth.startsWith("Bearer ") ||
      !sameSecret(auth.slice("Bearer ".length), options.token)
    ) {
      req.resume();
      res.writeHead(404, { "content-type": "application/json", "cache-control": "no-store" });
      res.end('{"error":"not found"}');
      return;
    }
    if (req.url === "/v1/prewarm") {
      req.resume();
      ensure().catch((error) => log(`[vibe-checker] prewarm failed: ${error instanceof Error ? error.message : error}`));
      res.writeHead(204, { "cache-control": "no-store" });
      res.end();
      return;
    }
    inFlight += 1;
    lastActive = Date.now();
    let settled = false;
    const done = () => {
      if (settled) return;
      settled = true;
      inFlight -= 1;
      lastActive = Date.now();
    };
    res.on("close", done);
    // the body waits (paused) while the checker starts
    req.pause();
    ensure().then(
      () => {
        if (res.writableEnded || res.destroyed) return;
        const upstream = http.request(
          {
            host: "127.0.0.1",
            port: childPort,
            method: "POST",
            path: "/v1/check",
            headers: {
              "content-type": req.headers["content-type"] ?? "application/json",
              ...(req.headers["content-length"] ? { "content-length": req.headers["content-length"] } : {}),
              host: `127.0.0.1:${childPort}`,
              authorization: `Bearer ${childToken}`,
            },
          },
          (answer) => {
            res.writeHead(answer.statusCode ?? 502, answer.headers);
            answer.pipe(res);
          },
        );
        upstream.on("error", () => {
          if (!res.headersSent) res.writeHead(502, { "content-type": "application/json", "cache-control": "no-store" });
          res.end('{"error":"unavailable"}');
        });
        // the API gave up: the checker's page busy with it is retired (vibe-checker.ts on its own port)
        res.on("close", () => {
          if (!res.writableEnded) upstream.destroy();
        });
        req.pipe(upstream);
        req.resume();
      },
      () => {
        req.resume();
        if (!res.headersSent) res.writeHead(503, { "content-type": "application/json", "cache-control": "no-store" });
        res.end('{"error":"unavailable"}');
      },
    );
  });
  server.requestTimeout = 0;
  server.headersTimeout = 10_000;
  const listening = new Promise<boolean>((resolve) => {
    server.once("error", (error) => {
      log(`[classic] window checker could not listen: ${error.message}`);
      resolve(false);
    });
    server.listen(options.port, "127.0.0.1", () => resolve(true));
  });

  return {
    listening,
    prewarm: () => {
      ensure().catch(() => undefined);
    },
    running: () => Boolean(child && !child.hasEnded()),
    stop: async () => {
      stopped = true;
      clearInterval(idleTimer);
      server.close();
      const current = child;
      child = null;
      if (current) await endChild(current);
    },
  };
}
