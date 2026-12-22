/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
type EditableFirstPagesSwitch = Window & { __docsImportFirstPagesEditableOff?: unknown };

export function importEditableFirstPagesEnabled(): boolean {
  if (typeof window === "undefined") return false;
  return !(window as EditableFirstPagesSwitch).__docsImportFirstPagesEditableOff;
}

/** On a `.local-file-preview-layer` whose first pages take input (the stylesheet
 * shows them while they settle, the ledger does not hide them). */
export const EDITABLE_PREVIEW_LAYER_ATTRIBUTE = "data-first-pages-editable";

/** Whether `element` is inside an import preview layer whose first pages take input. */
export function insideEditablePreviewLayer(element: Element | null | undefined): boolean {
  return Boolean(element?.closest(`.local-file-preview-layer[${EDITABLE_PREVIEW_LAYER_ATTRIBUTE}]`));
}
