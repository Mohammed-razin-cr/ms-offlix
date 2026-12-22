/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
let holds = 0;
let waiting: Array<() => void> = [];

/** The show is busy until the returned call (idempotent). */
export function holdShowBusy(): () => void {
  holds += 1;
  let released = false;
  return () => {
    if (released) return;
    released = true;
    holds -= 1;
    if (holds > 0) return;
    const resume = waiting;
    waiting = [];
    for (const go of resume) go();
  };
}

/** Whether a 3-D transition is playing now. */
export function showBusy(): boolean {
  return holds > 0;
}

/** Resolves at once when nothing holds the show busy, else when the last hold is released. */
export function whenShowQuiet(): Promise<void> {
  if (holds === 0) return Promise.resolve();
  return new Promise((resolve) => {
    waiting.push(resolve);
  });
}
