/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the typesetting measurement, a free compiled component of MR Office
// and not open source. Without it a deck's percentage line spacing uses the
// line boxes of its own tables, never ones measured in this browser.

export function measuredCssHalfEm(_family: unknown, _sizePx: unknown, _lineHeight: unknown, _fontWeight?: unknown): number | undefined {
  return undefined;
}

export function measuredLeadingPending(_doc: Document): boolean {
  return false;
}

export function measuredLeadingEpoch(): number {
  return 0;
}

export function flushMeasuredLeading(_doc: Document): boolean {
  return false;
}

export function useMeasuredLeadingVersion(): number {
  return 0;
}
