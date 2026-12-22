/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A PDF page's edits carry their round-trip records inline
 * (`[[MRNOTE_NATIVE_NOTE_V1|upsert|…]]`). The server leaves them out of search
 * text and snippets (app/services/search_text_markers.py); this is the guard
 * for anything older or from another path, so a record never reaches a row.
 * A record's payload holds no `]`, so it ends at its `]]`, or at the line's
 * end when it was cut short.
 */
const INTERNAL_MARKER = /\[\[MRNOTE_[A-Z0-9_]+(?:\|[^\]\n]*)?(?:\]\])?[ \t]*/g;

export function stripInternalMarkers(text: string): string {
  if (!text || !text.includes("[[MRNOTE_")) return text;
  return text.replace(INTERNAL_MARKER, "").replace(/[ \t]{2,}/g, " ").trim();
}
