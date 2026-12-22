/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the typesetting engine, a free compiled component of MR Office and
// not open source. Without it a paragraph being typed is measured again when
// the typing pauses.

export function typingMeasuredAtOnce(_win: Window | null | undefined, _ranges: ReadonlyArray<readonly [number, number]> | "all"): boolean {
  return false;
}
