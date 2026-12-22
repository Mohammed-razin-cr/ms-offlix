/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of a free compiled component of MR Office (the printed sheet's measured
// layout), not open source. Without it a sheet prints no list of its comments
// at its end.

export interface CommentListBlock {
  readonly lines: readonly CommentListLine[];
}
export type CommentListLine = readonly [label: string, text: string];

export const COMMENT_LIST_LINE_GAP_DOTS = 0;

export function commentListedAtEnd(_comment: unknown): boolean {
  return false;
}

export function commentListLines(..._args: unknown[]): CommentListLine[] {
  return [];
}

export function commentListPages(_lines: readonly CommentListLine[], _usableHeight: number, _pitch: number): CommentListLine[][] {
  return [];
}
