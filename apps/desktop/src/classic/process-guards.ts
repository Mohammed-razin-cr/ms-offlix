/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import fs from "node:fs";
import type { ChildProcess } from "node:child_process";
import type { Readable, Writable } from "node:stream";

/** Errors that only say the other end of a stream has gone. */
const GONE_CODES = new Set(["EPIPE", "ERR_STREAM_DESTROYED", "ERR_STREAM_WRITE_AFTER_END", "EBADF", "ECONNRESET", "EOF"]);

export function isGoneStreamError(error: unknown): boolean {
  const code = (error as { code?: unknown } | null)?.code;
  return typeof code === "string" && GONE_CODES.has(code);
}

const guarded = new WeakSet<object>();

/** A stream whose other end may go: its errors of that kind are dropped, any other is logged. */
export function guardStream(stream: Readable | Writable | null | undefined, name = "stream"): void {
  if (!stream || guarded.has(stream)) return;
  guarded.add(stream);
  stream.on("error", (error: unknown) => {
    if (!isGoneStreamError(error)) logGuarded(`${name} error`, error);
  });
}

/** The pipes of a process the app spawned. */
export function guardChildPipes(child: ChildProcess, name = "child"): void {
  guardStream(child.stdin, `${name} stdin`);
  guardStream(child.stdout, `${name} stdout`);
  guardStream(child.stderr, `${name} stderr`);
}

let logFile: string | null = null;
const held: string[] = [];
const HELD_MAX = 200;

/** Where the guarded errors are written (the app's logs folder, once it is known). */
export function setProcessGuardLog(file: string): void {
  logFile = file;
  if (!held.length) return;
  const lines = held.splice(0);
  try {
    fs.appendFileSync(file, lines.join(""));
  } catch {
    // A log that cannot be written is not a reason for a dialog.
  }
}

function describe(error: unknown): string {
  if (error instanceof Error) return error.stack || `${error.name}: ${error.message}`;
  try {
    return typeof error === "string" ? error : JSON.stringify(error);
  } catch {
    return String(error);
  }
}

/** Write one guarded error to the log (never to stdout or stderr, which may be what failed). */
export function logGuarded(what: string, error: unknown): void {
  const line = `${new Date().toISOString()} [${process.pid}] ${what}: ${describe(error)}\n`;
  if (!logFile) {
    if (held.length < HELD_MAX) held.push(line);
    return;
  }
  try {
    fs.appendFileSync(logFile, line);
  } catch {
    // Nothing more to do: no dialog either way.
  }
}

let installed = false;

/** Installed first thing in every process of the app (./entry.ts). */
export function installProcessGuards(): void {
  if (installed) return;
  installed = true;
  guardStream(process.stdout, "stdout");
  guardStream(process.stderr, "stderr");
  process.on("uncaughtException", (error) => {
    if (isGoneStreamError(error)) return;
    logGuarded("uncaught exception", error);
  });
  process.on("unhandledRejection", (reason) => {
    if (isGoneStreamError(reason)) return;
    logGuarded("unhandled rejection", reason);
  });
}

export function processGuardStateForTests(): { installed: boolean; held: number; logFile: string | null } {
  return { installed, held: held.length, logFile };
}
