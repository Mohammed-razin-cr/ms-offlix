/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * What the shell (./main.ts) does as its windows come and go, and as the
 * person opens the app again: the decisions, without Electron (their tests run
 * on Node).
 *
 * Page windows and helper windows. Besides the windows that show the app's
 * pages (and the hidden spare home window), the shell's main process makes
 * windows of its own: the AI's browser (hidden until it shows a page, hidden
 * again for a reply that is not one: ./agent-browser.ts), the "AI is using
 * your computer" notice (./agent-control.ts), the print pages (./printer.ts),
 * the download progress of LibreOffice and of an update (closed, they hide
 * while the download goes on), the AI-app pairing prompt. Electron counts all
 * of them: its `window-all-closed` did not come while one of them lived, and
 * the shell asked "is any window left?" of all of them. So with one of them
 * hidden somewhere:
 *  - closing the last page window did nothing on Windows -- no tray icon, no
 *    spare, and with "keep running in the tray" off no quit either: the app
 *    went on running with nothing on screen and no way to reach it but Task
 *    Manager;
 *  - on macOS no spare was made, and the Dock icon did nothing at all: the
 *    app opened no window because "a window" (the hidden one) existed;
 *  - the first page window was taken for a further one (not maximized as
 *    remembered, set off by 24 px).
 * The shell now asks these questions of its page windows only.
 *
 * Opened before it is ready. A start in the background (at login, the tray
 * icon shown, no window) takes seconds to be ready; opening the app meanwhile
 * -- its tray icon's Open, its icon or Start-menu entry again (a second
 * launch), the Dock -- did nothing: each asked for a window only once ready.
 * It is now remembered, and the window opens as the app is ready.
 *
 * Quitting. While the app quits (its windows closing, the services stopping,
 * up to 7 s on Windows) nothing opens a window: the tray's Open, a second
 * launch and the Dock made a window that the quit then closed again. A second
 * launch then (the person opening the app again just after quitting it) is
 * not lost: the app opens again once it has quit.
 */

export interface WindowLike {
  isDestroyed(): boolean;
  isVisible(): boolean;
}

/** The page windows among ``all`` (``isPage``: one the shell made for a page, the spare included), not destroyed. */
export function livePageWindows<T extends WindowLike>(all: readonly T[], isPage: (window: T) => boolean): T[] {
  return all.filter((window) => !window.isDestroyed() && isPage(window));
}

export type LastWindowAction = "none" | "keep-in-dock" | "keep-in-tray" | "quit";

/**
 * A page window has closed: what the app does when it was the last one
 * (``pagesOpen`` counts those left, the spare included). Nothing while it is
 * not ready yet (a window made and dropped at launch: the launch goes on) or
 * is quitting; macOS keeps the app in the Dock, Windows in its tray unless
 * the person turned that off, Linux quits.
 */
export function lastPageWindowAction(state: {
  readonly platform: NodeJS.Platform;
  readonly keepInTray: boolean;
  readonly ready: boolean;
  readonly quitting: boolean;
  readonly pagesOpen: number;
}): LastWindowAction {
  if (state.quitting || !state.ready || state.pagesOpen > 0) return "none";
  if (state.platform === "darwin") return "keep-in-dock";
  if (state.keepInTray) return "keep-in-tray";
  return "quit";
}

export type ReopenAction = "ignore" | "relaunch-after-quit" | "at-ready" | "take-spare" | "bring-forward" | "new-window";

/**
 * The person opens the app again with nothing to open (the tray's Open, a
 * second launch, the Dock): what the app does.
 *  - quitting: nothing now; a second launch (``relaunchable``) opens the app
 *    again once it has quit -- not while an update installs, which opens it itself;
 *  - not ready yet (a start in the background): a window as soon as it is;
 *  - the hidden spare home window: shown;
 *  - a page window: brought forward (``visible``: one is on screen already,
 *    which the system brings forward by itself: the Dock);
 *  - none: a new one.
 */
export function reopenAction(state: {
  readonly quitting: boolean;
  readonly installingUpdate?: boolean;
  readonly relaunchable?: boolean;
  readonly ready: boolean;
  readonly spare: boolean;
  readonly pageWindow: boolean;
  readonly visible?: boolean;
}): ReopenAction {
  if (state.quitting) return state.relaunchable && !state.installingUpdate ? "relaunch-after-quit" : "ignore";
  if (!state.ready) return "at-ready";
  if (state.spare) return "take-spare";
  if (state.pageWindow) return state.visible ? "ignore" : "bring-forward";
  return "new-window";
}

/** A window asked for before the app was ready: made once it is (once). */
export class OpenAtReady {
  private asked = false;

  ask(): void {
    this.asked = true;
  }

  /** Whether one is asked for and not yet made. */
  pending(): boolean {
    return this.asked;
  }

  /** Whether one was asked for; asked again only by a new ask(). */
  take(): boolean {
    const asked = this.asked;
    this.asked = false;
    return asked;
  }
}

export type StartFailureNotice = "dialog" | "none";

/**
 * The app could not start (a service did not start): a dialog only when the
 * person started it and is waiting for it. Not for a start in the background
 * at login (nothing of the app is on screen: a modal error at login for an app
 * nobody opened; the app ends quietly and the next opening tries again and
 * says why), not while the app quits (a service still starting is ended by
 * the quit), not for automated runs.
 */
export function startFailureNotice(state: {
  readonly hidden: boolean;
  readonly quitting: boolean;
  readonly background: boolean;
  readonly openedSince: boolean;
}): StartFailureNotice {
  if (state.hidden || state.quitting) return "none";
  if (state.background && !state.openedSince) return "none";
  return "dialog";
}

/** The arguments a launch made while the app quit is opened again with, after
 * the quit: the app's own switches (``argv``: the second launch's) and what it
 * was given to open (``open``: its documents and links, once each), never the
 * login's background switch (the person opened it). ``script``: an unpacked
 * run's first argument (``electron <script>``), kept. */
export function relaunchArgsOf(argv: readonly string[], open: readonly string[], background: string, script = false): string[] {
  const kept = script && argv[1] ? [argv[1]] : [];
  const own = argv.slice(script ? 2 : 1).filter((arg) => arg.startsWith("--") && arg !== background);
  return [...kept, ...own, ...new Set(open)];
}
