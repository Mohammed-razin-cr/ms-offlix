/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The comment ranges a field or a cross-reference stands in, carried through
 * the collaboration room.
 *
 * Word's comment range is its two ends (ECMA-376 17.13.4.3-4): a field inside
 * it -- a Zotero or EndNote citation in a commented sentence, or the one form
 * field a comment is ranged over (corpus R08-D31) -- is commented. The editor
 * marks the atom with the thread's `comment` mark; the room keeps no mark on
 * an inline atom, so every page saved through it held its commented fields
 * unmarked: the range broken in two around each citation, the full writer
 * refusing the document and the save leaving out the paragraphs whose comment
 * runs no longer met the file's (corpus R520-D05 LIVE, two threads over 39
 * citations, 17 paragraphs). The marks are carried as the atom's own
 * `commentRanges` (thread ids, in order), the shared atom mark carrier
 * (atomMarkCarrier.ts); a deleted comment takes its mark off and the
 * attribute follows. The API states the attribute on every body it stores and
 * reads it as the marks (document_docx_comments with_atom_comment_carriers /
 * with_atom_comment_marks_carried).
 */
import type { Mark } from "@tiptap/pm/model";

import { createAtomMarkCarrier } from "./atomMarkCarrier";
import { COMMENT_MARK_NAME, sanitizeThreadId } from "@mrnote/core/web/components/console/editor/native-document/comments.ts";

export const COMMENT_RANGES_CARRIER_ATTR = "commentRanges";

/** The atoms a comment's range marks (the API's
 * DOCUMENT_COMMENT_INLINE_ATOM_TYPES). */
export const COMMENT_RANGES_CARRIER_TYPES: ReadonlySet<string> = new Set(["documentField", "crossRef"]);

/** Threads one atom may stand in (the import's bound for a run). */
const MAX_COMMENT_RANGES = 500;

/** The carrier in canonical form: thread ids, once each, `null` for none. */
export function commentRangesCarrier(value: unknown): string[] | null {
  if (!Array.isArray(value)) return null;
  const ids: string[] = [];
  for (const item of value.slice(0, MAX_COMMENT_RANGES)) {
    const id = sanitizeThreadId(item);
    if (id && id === item && !ids.includes(id)) ids.push(id);
  }
  return ids.length > 0 ? ids : null;
}

function threadIds(marks: readonly Mark[]): string[] | null {
  return commentRangesCarrier(marks.map((mark) => mark.attrs.threadId));
}

export const AtomCommentCarrier = createAtomMarkCarrier({
  name: "atomCommentCarrier",
  markName: COMMENT_MARK_NAME,
  attr: COMMENT_RANGES_CARRIER_ATTR,
  // A copy pasted elsewhere keeps no comment (commentExtension
  // transformPasted, WUA 039): the mark's own span decides, never a copy of
  // this attribute put back as marks.
  htmlAttr: null,
  types: COMMENT_RANGES_CARRIER_TYPES,
  normalize: commentRangesCarrier,
  fromMarks: threadIds,
  toMarks: (markType, carrier) => carrier.map((threadId) => markType.create({ threadId })),
});
