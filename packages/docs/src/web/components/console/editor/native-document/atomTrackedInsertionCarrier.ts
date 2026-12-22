/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A tracked insertion on an inline atom (a line break, a note reference, an
 * equation) that survives the collaboration room.
 *
 * The room's binding (y-tiptap) keeps an element's attributes, never the
 * marks on an inline atom, so the insertion mark on a note reference or a
 * line break typed with Track Changes on was gone once the page came back
 * from the room: the review pane lost the revision and Reject All left the
 * object (live Word audit WUA 045, WUA 228). The mark is carried as the
 * atom's own attribute, as the break's run formatting already is
 * (documentHardBreakRunFormat `docxRunMarks`):
 *
 * - while a mark is on the atom, the attribute states its attributes;
 * - an atom with the attribute and no mark takes the mark back (the page
 *   read from the room), unless this very change took the mark off (an
 *   accepted insertion), in which case the attribute goes too.
 *
 * The API's revision projection reads the same attribute
 * (document_export_revision_policy), so the export, Accept and Reject see
 * the revision whichever way the page was stored. The mechanism is the
 * shared atom mark carrier (atomMarkCarrier.ts).
 */
import { createAtomMarkCarrier } from "./atomMarkCarrier";
import { INSERTION_MARK_NAME } from "@mrnote/core/web/components/console/editor/native-document/trackChanges.ts";

export const TRACKED_INSERTION_CARRIER_ATTR = "trackedInsertion";

/** The atoms an insertion mark can be on (trackChanges.ts
 * TRACKED_INSERTION_INLINE_ATOM_NAMES, the API's
 * DOCUMENT_TRACK_INSERTION_INLINE_ATOM_TYPES). */
export const TRACKED_INSERTION_CARRIER_TYPES: ReadonlySet<string> = new Set([
  "inlineMath",
  "footnoteRef",
  "hardBreak",
  "documentField",
]);

const CARRIED_KEYS = ["author", "timestamp", "revisionId", "moveId", "moveRole", "moveRangeId"] as const;

/** The mark's attributes the carrier states (bounded, nulls left out). */
export function trackedInsertionCarrier(value: unknown): Record<string, string | number> | null {
  if (!value || typeof value !== "object" || Array.isArray(value)) return null;
  const source = value as Record<string, unknown>;
  const out: Record<string, string | number> = {};
  for (const key of CARRIED_KEYS) {
    const item = source[key];
    if (typeof item === "string" && item.length <= 256) out[key] = item;
    else if (typeof item === "number" && Number.isFinite(item)) out[key] = item;
  }
  return Object.keys(out).length > 0 ? out : null;
}

export const AtomTrackedInsertionCarrier = createAtomMarkCarrier({
  name: "atomTrackedInsertionCarrier",
  markName: INSERTION_MARK_NAME,
  attr: TRACKED_INSERTION_CARRIER_ATTR,
  htmlAttr: "data-tracked-insertion",
  types: TRACKED_INSERTION_CARRIER_TYPES,
  normalize: trackedInsertionCarrier,
  fromMarks: (marks) => trackedInsertionCarrier(marks[0]?.attrs),
  toMarks: (markType, carrier) => [markType.create(carrier)],
});
