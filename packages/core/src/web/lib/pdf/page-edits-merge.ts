/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the PDF native rewriting engine, a free compiled component of MR
// Office and not open source. Without it a window writes its page edits as it
// holds them: this window's state wins whole, as a single window always does.
import type { PageEditState } from "./page-ops";

export function mergePageEditStates(_base: PageEditState, local: PageEditState, _remote: PageEditState): PageEditState {
  return local;
}

export function notePageEditsSaved(_dataItemId: string, _origin: object): void {}

export function onPageEditsSaved(_listener: (event: { dataItemId: string; origin: object }) => void): () => void {
  return () => {};
}
