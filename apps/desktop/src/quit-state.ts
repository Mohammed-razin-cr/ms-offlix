/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whether the app is quitting now: one answer for every part of the app.
 *
 * A quit can be called off after it began. MRNote Classic / MR Office first
 * hold every quit while the pages settle their edits (classic/main.ts
 * quitWhenSettled), and a page that could not save asks "Leave / Stay": Stay
 * calls the quit off. Each part of the app used to set its own "quitting"
 * flag on before-quit and never cleared it, and some stopped their work there:
 * a quit the person called off with Stay had already cancelled the LibreOffice
 * and local-model downloads and the macOS update's, made every later failure
 * of those silent, kept the spare home window from being made again and every
 * later crash of a background service from being noticed -- for the rest of
 * the run.
 *
 * Now the shell says when a quit begins (markQuitUnderWay, at before-quit)
 * and when it is called off (markQuitCancelled), and the others ask
 * (quitUnderWay). Work that a quit stops is stopped at will-quit, once every
 * window has closed and the quit can no longer be called off. No Electron
 * here (its tests run on Node).
 */

let underWay = false;

/** A quit has begun and has not been called off. */
export function quitUnderWay(): boolean {
  return underWay;
}

/** before-quit: a quit has begun. */
export function markQuitUnderWay(): void {
  underWay = true;
}

/** A page asked to stay (or the quit was otherwise called off): the app goes on. */
export function markQuitCancelled(): void {
  underWay = false;
}
