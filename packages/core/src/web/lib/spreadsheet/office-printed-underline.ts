/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Measured typesetting data, part of a free compiled component of MR Office
// and not open source. Without it a printed cell's underline is the browser's.

export function officePrintedUnderlineDots(
  _font: { readonly family?: string; readonly sizePt?: number; readonly bold?: boolean },
  _scale = 1,
): { top: number; thickness: number } | undefined {
  return undefined;
}
