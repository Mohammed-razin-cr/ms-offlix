/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
interface Maximizable {
  maximize(): void;
}

const whenShown = new WeakSet<object>();

/** As a window is made: maximized now when it will be shown at once, else marked for when it is. */
export function maximizeAtCreation(window: Maximizable, options: { maximized: boolean; first: boolean; hidden: boolean }): void {
  if (!options.maximized || !options.first) return;
  if (options.hidden) whenShown.add(window);
  else window.maximize();
}

/** As a marked window is shown (just before its show()): maximized then. Whether it was marked. */
export function maximizeAsShown(window: Maximizable): boolean {
  if (!whenShown.delete(window)) return false;
  window.maximize();
  return true;
}
