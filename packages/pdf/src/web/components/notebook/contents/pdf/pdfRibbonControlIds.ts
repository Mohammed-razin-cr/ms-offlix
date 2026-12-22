/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export const PDF_RIBBON_LAB_CONTROL_IDS: Readonly<Record<string, string>> = {
  "pdf-insert-text-comment": "PDFCTL.RIBBON.INSERT.TEXT_COMMENT",
  // The Insert tab's menu of the other comment kinds. It was drawn as "···",
  // which in a single-line ribbon reads as an overflow button (and the owner
  // wants no "…" there at all): with the flag on it is drawn as a comment and
  // has an id of its own, so the shared controls can give it its own icon.
  "pdf-insert-more-comments": "PDFCTL.RIBBON.INSERT.MORE_COMMENTS",
  "pdf-object-graph-open-review": "PDFCTL.RIBBON.ANNOTATE.REVIEW_BOARD",
  "pdf-featured-extract-text": "PDFCTL.RIBBON.TOOLS.EXTRACT_TEXT",
  "pdf-featured-extract-images": "PDFCTL.RIBBON.TOOLS.EXTRACT_IMAGES",
  "pdf-featured-screenshot-text": "PDFCTL.RIBBON.TOOLS.SCREENSHOT_TEXT",
  "pdf-featured-fill-form": "PDFCTL.RIBBON.TOOLS.FILL_FORM",
  "pdf-featured-add-form-field": "PDFCTL.RIBBON.TOOLS.ADD_FORM_FIELD",
  "pdf-featured-edit-form-field": "PDFCTL.RIBBON.TOOLS.EDIT_FORM_FIELD",
  "pdf-featured-detect-fields": "PDFCTL.RIBBON.TOOLS.DETECT_FIELDS",
};

/** The control id of the command declared with `testId`; none with the flag off. */
export function pdfRibbonLabControlId(testId: string, enabled: boolean = false): string | undefined {
  return enabled ? PDF_RIBBON_LAB_CONTROL_IDS[testId] : undefined;
}
