/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// What the other people in a workbook are typing: a local file has none.

export * from "@mrnote/core/web/__stubs__/lib/collab/cell-draft-presence.ts";

const NO_DRAFTS: ReadonlyMap<number, never> = new Map();

export function createCellDraftPublisher(..._args: unknown[]): { publish(draft: unknown): void; dispose(): void } {
  return { publish() {}, dispose() {} };
}

export function useCellDrafts(..._args: unknown[]): ReadonlyMap<number, never> {
  return NO_DRAFTS;
}
