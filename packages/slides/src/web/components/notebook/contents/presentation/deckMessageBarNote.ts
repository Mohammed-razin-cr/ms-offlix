/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Which of a deck window's Message Bar notes stands when several hold at once
 * (one bar, one message: OfficeMessageBar).
 *
 *  1. `cannotSave`: words in this window the server does not have and cannot
 *     take now (the page turned read-only). The only one that loses work if
 *     it is not seen, and it has the way out.
 *  2. `firstSlidesAside`: an edit of the first slides the page does not hold,
 *     kept as a version for 30 days. The save face is not "Saved" for it.
 *  3. `restoreClash`: a restore kept the member's slide as a copy beside what
 *     someone saved meanwhile. Both are saved: it says where the copy went.
 *
 * Then the window's other notes, in their own order (`otherwise`).
 */
import type { OfficeRailNote } from "@mrnote/core/web/components/office-ribbon/OfficeEditorActionRail.tsx";

export type DeckMessageBarNoteKind = "cannotSave" | "firstSlidesAside" | "restoreClash";

export const DECK_MESSAGE_BAR_NOTE_ORDER: readonly DeckMessageBarNoteKind[] = ["cannotSave", "firstSlidesAside", "restoreClash"];

export function deckMessageBarNote(
  notes: Partial<Record<DeckMessageBarNoteKind, OfficeRailNote | undefined | null | false>>,
  otherwise: OfficeRailNote | undefined,
): OfficeRailNote | undefined {
  for (const kind of DECK_MESSAGE_BAR_NOTE_ORDER) {
    const note = notes[kind];
    if (note) return note;
  }
  return otherwise;
}
