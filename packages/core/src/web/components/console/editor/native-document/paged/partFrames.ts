/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the pagination engine, a free compiled component of MR Office and
// not open source. Without it a document's later parts go into the page in
// one step, as they arrive.
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import type { EditorView } from "@tiptap/pm/view";

export const PART_FRAME_BUDGET_MS = 0;

export function partFramesOff(): boolean {
  return true;
}

export async function appendPartInFrames(_view: EditorView, _nodes: readonly ProseMirrorNode[], _budgetMs?: number): Promise<boolean | "partial"> {
  return false;
}
