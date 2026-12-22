/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Measured typesetting data, part of a free compiled component of MR Office
// and not open source. Without it a printed cell's text is not cut to a band.

export const OFFICE_PRINTED_TEXT_BAND_DOTS = 0;
export const OFFICE_PRINTED_TEXT_BAND_MAX_SCALE = 0;

export function officePrintedTextBandDots(_scale: number): { top: number; bottom: number } {
  return { top: 0, bottom: 0 };
}

export function officePrintedTextBandScale(_scale: number): boolean {
  return false;
}

export function officePrintedTextBandStart(_pageCols: readonly number[], _opensBand: (col: number) => boolean): number {
  return -1;
}

export function officePrintedTextBanded(_pageCols: readonly number[], _start: number, _col: number): boolean {
  return false;
}
