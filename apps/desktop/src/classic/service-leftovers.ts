/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The processes a launch leaves behind are ended: at its quit for certain,
 * and at the next launch should any still run.
 *
 * Every quit stops the services in steps: asked (Windows: the API's POST
 * /desktop/shutdown; elsewhere SIGTERM to each service's process group), a
 * bounded wait, then the whole tree ended (taskkill /T /F; SIGKILL to the
 * group). On macOS and Linux that last step was a timer of the app's own,
 * 8 s after the SIGTERM -- and the app had exited long before it fired, so a
 * service (or anything it started) that did not end on SIGTERM was never
 * killed. It is now a small reaper the system runs (``reapLater``), which
 * outlives the app.
 *
 * Should the app itself end without its quit (a crash, Task Manager's End
 * task, an installer's kill, the computer put to sleep mid-quit), the
 * services end themselves when they see it gone (their parent watch). A
 * service that did not -- hung, or whose watch was fooled by a reused pid --
 * held its memory, and the web server its port: the next launch then waited
 * 10 s for the remembered port and gave it up for a temporary one, its
 * AutoRecover drafts out of reach (./web-port.ts). Each launch now records
 * the processes it started (``LaunchRecord``, in the data folder: pid and
 * start time); the next launch ends any of them still running once their app
 * is gone -- the same process, by its start time, never another one that
 * took its pid since.
 *
 * Node only (its tests run on Node); the shell (./main.ts, ./services.ts)
 * names the file and spawns.
 */

import { execFile, spawn } from "node:child_process";
import fs from "node:fs";
import path from "node:path";

export interface RecordedProcess {
  readonly name: string;
  readonly pid: number;
  /** When it was started (ms since the epoch, the app's clock). */
  readonly startedAt: number;
  /** POSIX: it leads a process group of its own (ended as a group). */
  readonly group?: boolean;
}

export interface LaunchRecord {
  readonly v: 1;
  /** The app's main process, and when it started. */
  readonly parent: number;
  readonly parentStartedAt: number;
  readonly processes: readonly RecordedProcess[];
}

/** How far a process's start time may be from the one recorded (the system's is to the second). */
export const START_TOLERANCE_MS = 5_000;

const validPid = (pid: unknown): pid is number => typeof pid === "number" && Number.isInteger(pid) && pid > 0;

export function parseLaunchRecord(text: string): LaunchRecord | null {
  try {
    const value = JSON.parse(text) as Partial<LaunchRecord>;
    if (value.v !== 1 || !validPid(value.parent) || typeof value.parentStartedAt !== "number" || !Array.isArray(value.processes)) {
      return null;
    }
    const processes = value.processes.filter(
      (item): item is RecordedProcess =>
        Boolean(item) && typeof item.name === "string" && validPid(item.pid) && typeof item.startedAt === "number",
    );
    return { v: 1, parent: value.parent, parentStartedAt: value.parentStartedAt, processes };
  } catch {
    return null;
  }
}

/** The record with ``entry`` added (``parent``: this launch's main process; a record of another launch is replaced). */
export function withProcess(record: LaunchRecord | null, parent: { pid: number; startedAt: number }, entry: RecordedProcess): LaunchRecord {
  const mine = record && record.parent === parent.pid && Math.abs(record.parentStartedAt - parent.startedAt) <= START_TOLERANCE_MS;
  const processes = mine ? record.processes.filter((item) => item.pid !== entry.pid) : [];
  return { v: 1, parent: parent.pid, parentStartedAt: parent.startedAt, processes: [...processes, entry] };
}

/** ``startedAt`` of the process ``pid`` now (null: not running, or not known). */
export type StartTimeOf = (pid: number) => Promise<number | null>;

const sameStart = (actual: number | null, recorded: number) => actual !== null && Math.abs(actual - recorded) <= START_TOLERANCE_MS;

/** Whether a process ``pid`` runs (cheap: no process is started to ask). */
export function pidRuns(pid: number): boolean {
  try {
    process.kill(pid, 0);
    return true;
  } catch (error) {
    // Running as someone else: running.
    return (error as NodeJS.ErrnoException).code === "EPERM";
  }
}

export interface ProcessCheck {
  readonly runs: (pid: number) => boolean;
  readonly startTimeOf: StartTimeOf;
}

/**
 * The recorded processes to end now: none while their app still runs (its
 * main process, started when recorded: a quit still under way, or the app
 * itself); else each one still running that started when it was recorded.
 * A start time is asked of the system only for a pid that runs (after a
 * clean quit none does: a launch starts no process for this).
 */
export async function leftoversOf(record: LaunchRecord | null, check: ProcessCheck, self = process.pid): Promise<RecordedProcess[]> {
  if (!record || !record.processes.length) return [];
  const same = async (pid: number, recorded: number) => check.runs(pid) && sameStart(await check.startTimeOf(pid), recorded);
  if (record.parent !== self && (await same(record.parent, record.parentStartedAt))) return [];
  const left: RecordedProcess[] = [];
  for (const item of record.processes) {
    if (item.pid !== self && (await same(item.pid, item.startedAt))) left.push(item);
  }
  return left;
}

/** The system's start time of ``pid`` (null when it does not run or cannot be read). */
export const systemStartTimeOf: StartTimeOf = (pid) =>
  new Promise((resolve) => {
    if (!validPid(pid)) {
      resolve(null);
      return;
    }
    const done = (error: Error | null, stdout: string) => {
      const text = String(stdout ?? "").trim();
      if (error || !text) {
        resolve(null);
        return;
      }
      const at = Date.parse(text);
      resolve(Number.isFinite(at) ? at : null);
    };
    if (process.platform === "win32") {
      execFile(
        "powershell.exe",
        ["-NoProfile", "-NonInteractive", "-Command", `(Get-Process -Id ${pid} -ErrorAction Stop).StartTime.ToUniversalTime().ToString('o')`],
        { timeout: 15_000, windowsHide: true },
        (error, stdout) => done(error, String(stdout)),
      );
    } else {
      // "Fri Nov 27 10:13:22 2026", in the computer's time zone (Date.parse reads it so).
      execFile("ps", ["-o", "lstart=", "-p", String(pid)], { timeout: 5_000, env: { ...process.env, LC_ALL: "C" } }, (error, stdout) =>
        done(error, String(stdout)),
      );
    }
  });

/** End ``item`` and what it started: its process group (POSIX) or its tree (Windows). */
export function endProcessTree(item: { pid: number; group?: boolean }): void {
  if (process.platform === "win32") {
    const child = spawn(taskkillPath(), ["/pid", String(item.pid), "/t", "/f"], { windowsHide: true, stdio: "ignore" });
    // taskkill missing or refused: nothing more to do (never an uncaught error).
    child.on("error", () => undefined);
    return;
  }
  try {
    process.kill(item.group ? -item.pid : item.pid, "SIGKILL");
  } catch {
    try {
      process.kill(item.pid, "SIGKILL");
    } catch {
      // Already gone.
    }
  }
}

/** Windows' taskkill by its full path (a PATH without System32 found none: the stop failed with an uncaught error). */
export function taskkillPath(): string {
  const root = process.env.SystemRoot || process.env.SYSTEMROOT || process.env.windir || "C:\\Windows";
  return path.win32.join(root, "System32", "taskkill.exe");
}

/**
 * POSIX: SIGKILL to ``targets`` (a group when ``group``) after ``ms``, by a
 * reaper the system runs -- the app has usually exited by then, and a timer
 * of its own never fired. A target gone by then is left alone (the group's
 * id is free; kill fails quietly).
 */
export function reapLater(targets: readonly { pid: number; group?: boolean }[], ms: number): void {
  if (process.platform === "win32" || !targets.length) return;
  const ids = targets.filter((item) => validPid(item.pid)).map((item) => (item.group ? `-${item.pid}` : String(item.pid)));
  if (!ids.length) return;
  const script = 'sleep "$1"; shift; for id in "$@"; do kill -9 -- "$id" 2>/dev/null || kill -9 "$id" 2>/dev/null; done; exit 0';
  try {
    const reaper = spawn("/bin/sh", ["-c", script, "mrai-reap", String(Math.max(1, Math.ceil(ms / 1000))), ...ids], {
      detached: true,
      stdio: "ignore",
    });
    reaper.on("error", () => undefined);
    reaper.unref();
  } catch {
    // No shell: the services' own parent watch is what is left.
  }
}

/** The record file's contents now (null: none, unreadable). */
export function readLaunchRecord(file: string): LaunchRecord | null {
  try {
    return parseLaunchRecord(fs.readFileSync(file, "utf8"));
  } catch {
    return null;
  }
}

/** ``entry`` added to this launch's record (written whole: a reader never sees half of it). Never throws. */
export function recordProcess(file: string, entry: RecordedProcess, parent = { pid: process.pid, startedAt: processStartedAt() }): void {
  try {
    const next = withProcess(readLaunchRecord(file), parent, entry);
    const partial = `${file}.${process.pid}.partial`;
    fs.writeFileSync(partial, JSON.stringify(next));
    fs.renameSync(partial, file);
  } catch {
    // Not recorded: only the next launch's clean-up of it is lost.
  }
}

/** When this process started (ms since the epoch). */
export function processStartedAt(): number {
  return Math.round(Date.now() - process.uptime() * 1000);
}

/**
 * At a launch: the last launch's processes still running, its app gone, are
 * ended (logged by ``log``); resolves once they have been told. Never throws.
 */
export async function endLeftovers(
  file: string,
  log: (line: string) => void,
  check: ProcessCheck = { runs: pidRuns, startTimeOf: systemStartTimeOf },
  end: (item: RecordedProcess) => void = endProcessTree,
  graceMs = LEFTOVER_GRACE_MS,
): Promise<RecordedProcess[]> {
  try {
    const found = await leftoversOf(readLaunchRecord(file), check);
    if (!found.length) return [];
    // A quick quit and reopen: the last launch's services may be finishing
    // their own shutdown (the API keeps its launch cache, up to 8 s after its
    // app): they are given that, and only what still runs then is ended.
    const deadline = Date.now() + graceMs;
    let left = found;
    while (left.length && Date.now() < deadline) {
      await new Promise((resolve) => setTimeout(resolve, 250));
      left = left.filter((item) => check.runs(item.pid));
    }
    for (const item of left) {
      log(`ending ${item.name} (pid ${item.pid}) left running by the last launch`);
      end(item);
    }
    return left;
  } catch {
    return [];
  }
}

/** How long a leftover is given to end by itself before it is ended (the API's own shutdown grace). */
export const LEFTOVER_GRACE_MS = 8_000;
