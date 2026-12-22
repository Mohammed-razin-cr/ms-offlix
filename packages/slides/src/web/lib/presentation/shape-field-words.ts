/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export function shapeFieldWords(blankDraft: string | null, held: string | null, labelWords: string | undefined): string {
  if (blankDraft !== null) return blankDraft;
  if (held !== null) return held;
  return labelWords ?? "";
}
