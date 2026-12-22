/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * What the app does when one of its background services (the API, the web
 * server) ends.
 *
 * Quitting MR Office from the Windows tray showed "A background part of MR
 * Office stopped -- 'api' exited (0)" with Restart / Quit (GitHub issue #1):
 * an ordinary quit read as a crash. ./service-stops.ts already knows a stop
 * the app asked for; but a service also ends on its own while the app is
 * leaving -- its parent watch once the shell is on its way out, a taskkill of
 * its tree, the system ending the session (shutdown, sign-out: Windows ends
 * child processes with 1 or 0xC000013A), an installer closing the app for an
 * update -- before the app has asked or marked anything. So:
 *
 *  - from the moment the app is leaving (before-quit, will-quit, the session
 *    ending), no service's end is reported, whatever its code;
 *  - a service that ends cleanly (code 0, no signal) is no crash either: it is
 *    logged, and started again quietly when nothing of the app is on screen
 *    (the next file opened finds it ready);
 *  - only an end the app did not ask for, while it is not leaving, with a code
 *    other than 0 or by a signal, is told to the person -- by a notification
 *    they can dismiss (clicking it restarts the app), never a modal dialog,
 *    and only when something of the app is on screen; otherwise the app
 *    restarts quietly (at most a few times: ./prelaunch-agent.ts).
 */

export type ServiceExitAction = "ignore" | "restart-quietly" | "notify";

export interface ServiceExit {
  /** The app is leaving: before-quit has run, or will-quit, or the session is ending. */
  readonly leaving: boolean;
  /** The app asked this service to stop (./service-stops.ts). */
  readonly askedToStop: boolean;
  readonly code: number | null;
  readonly signal: NodeJS.Signals | null;
  /** A window of the app is on screen (not the hidden spare). */
  readonly somethingShown: boolean;
}

export function serviceExitAction(exit: ServiceExit): ServiceExitAction {
  if (exit.leaving || exit.askedToStop) return "ignore";
  const clean = exit.code === 0 && !exit.signal;
  if (!exit.somethingShown) return "restart-quietly";
  return clean ? "ignore" : "notify";
}
