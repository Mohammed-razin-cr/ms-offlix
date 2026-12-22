/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the pagination engine, a free compiled component of MR Office and
// not open source. Without it a block the page ledger moves to another page
// takes its decorations as the editor's own mapping leaves them.
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import type { Transaction } from "@tiptap/pm/state";
import type { Decoration, DecorationSet } from "@tiptap/pm/view";

export interface CarriedBlockDecorations {
  set: DecorationSet;
  blocks: ReadonlySet<ProseMirrorNode>;
  carried: readonly Decoration[];
}

export function isLedgerMove(_transaction: Transaction): boolean {
  return false;
}

export function movedBlockCarryOn(): boolean {
  return false;
}

export function carryMovedBlockDecorations(_transaction: Transaction, _previous: DecorationSet, mapped: DecorationSet, _oldDoc?: ProseMirrorNode): CarriedBlockDecorations {
  return { set: mapped, blocks: new Set(), carried: [] };
}
