/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { printDateFieldResult } from "./documentFieldCodes";

/**
 * A printed or exported copy's PRINTDATE fields show the print's own date
 * (Word 16, cp1-datefield: Save as PDF shows today, the stored result stays
 * the one the file holds, and the document is not dirtied). Only the copy's
 * text changes: the page's field keeps its result until F9 updates it. A
 * locked field (Ctrl+F11) and one showing its code keep what they show.
 * DATE and TIME need nothing here: the screen already shows them as of now.
 * Returns how many fields the copy shows the print date in.
 */
export function applyPrintDateFields(root: ParentNode, now: Date = new Date()): number {
  let count = 0;
  for (const field of Array.from(root.querySelectorAll<HTMLElement>('[data-type="document-field"][data-field-type="NATIVE"]'))) {
    if (field.getAttribute("data-field-locked") === "true" || field.getAttribute("data-field-code-shown") === "true") continue;
    const shown = printDateFieldResult(field.getAttribute("data-field-instruction") ?? "", now);
    if (shown === null) continue;
    if (field.textContent !== shown) field.textContent = shown;
    count += 1;
  }
  return count;
}
