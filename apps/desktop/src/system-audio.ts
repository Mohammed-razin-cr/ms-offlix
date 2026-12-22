/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { ipcMain, type IpcMainInvokeEvent, type Session } from "electron";

const ARMED_FOR_MS = 10_000;
const armed = new Map<number, number>();

/** Whether this computer can give loopback audio at all. */
export function systemAudioSupported(platform: NodeJS.Platform = process.platform, version: string = process.getSystemVersion()): boolean {
  if (platform === "win32") return true;
  if (platform !== "darwin") return false;
  const [major = 0, minor = 0] = version.split(".").map((part) => Number.parseInt(part, 10) || 0);
  return major > 14 || (major === 14 && minor >= 2);
}

/** The window asked for system audio and its next display-media request is that one (taken once). */
export function takeSystemAudioRequest(webContentsId: number | undefined, now = Date.now()): boolean {
  if (webContentsId === undefined) return false;
  const until = armed.get(webContentsId);
  armed.delete(webContentsId);
  return until !== undefined && until >= now;
}

export function hasArmedSystemAudio(now = Date.now()): boolean {
  for (const [id, until] of armed) {
    if (until >= now) return true;
    armed.delete(id);
  }
  return false;
}

/**
 * Registers `mrai:prepare-system-audio`. `allowed(event)` is the app's own check that the ask comes from
 * its own page; `onArmed()` lets the app make sure its display-media handler is the one that runs (macOS's
 * own picker would otherwise answer, without loopback).
 */
export function installSystemAudioBridge(allowed: (event: IpcMainInvokeEvent) => boolean, onArmed?: () => void): void {
  ipcMain.handle("mrai:prepare-system-audio", (event) => {
    if (!allowed(event)) return { ok: false, reason: "unavailable" };
    if (!systemAudioSupported()) return { ok: false, reason: "unavailable" };
    armed.set(event.sender.id, Date.now() + ARMED_FOR_MS);
    onArmed?.();
    return { ok: true };
  });
}

type DisplayMediaHandler = NonNullable<Parameters<Session["setDisplayMediaRequestHandler"]>[0]>;
type DisplayMediaRequest = Parameters<DisplayMediaHandler>[0];
type DisplayMediaCallback = Parameters<DisplayMediaHandler>[1];

/**
 * Answers an armed request (true), or leaves it to the app (false). The video is the asking frame itself
 * (the page drops it at once); asking for a screen would need screen-recording permission for nothing.
 */
export function answerSystemAudioRequest(request: DisplayMediaRequest, callback: DisplayMediaCallback, webContentsId: number | undefined): boolean {
  if (!takeSystemAudioRequest(webContentsId)) return false;
  if (!request.frame || !request.audioRequested) {
    callback({});
    return true;
  }
  callback({ video: request.frame, audio: "loopback" });
  return true;
}
