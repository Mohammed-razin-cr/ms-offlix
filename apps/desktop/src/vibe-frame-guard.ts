/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { App, WebContents } from "electron";

export const WINDOW_FRAME_PATHS: readonly string[] = Object.freeze(["/sandbox-frame.html", "/code-sandbox.html", "/python-sandbox.html"]);

/** Whether `url` is a document a window runs in, on the app's own origin (or a srcdoc frame). */
export function isWindowFrameUrl(url: string, appOrigin: string): boolean {
  if (url === "about:srcdoc") return true;
  try {
    const parsed = new URL(url);
    return parsed.origin === new URL(appOrigin).origin && WINDOW_FRAME_PATHS.includes(parsed.pathname);
  } catch {
    return false;
  }
}

/** A subframe holding a window's document may not navigate anywhere; every other frame may. */
export function frameMayNavigate(fromUrl: string, appOrigin: string): boolean {
  return !isWindowFrameUrl(fromUrl, appOrigin);
}

/** Refuse, before its request starts, every navigation of a frame holding a window's document. */
export function guardWindowFrames(contents: WebContents, appOrigin: () => string, onRefused?: (url: string) => void): void {
  contents.on("will-frame-navigate", (event) => {
    if (event.isMainFrame) return;
    const from = event.frame?.url ?? "";
    if (frameMayNavigate(from, appOrigin())) return;
    event.preventDefault();
    onRefused?.(event.url);
  });
}

/** The Chromium switches for windows (before the app is ready): no DNS prefetching, sandboxed frames in processes of their own. */
export function applyWindowFrameSwitches(app: App): void {
  app.commandLine.appendSwitch("dns-prefetch-disable");
  const features = app.commandLine.getSwitchValue("enable-features");
  const merged = new Set(features ? features.split(",").filter(Boolean) : []);
  merged.add("IsolateSandboxedIframes");
  app.commandLine.appendSwitch("enable-features", [...merged].join(","));
}
