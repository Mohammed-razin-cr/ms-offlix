/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { type CSSProperties, type ReactNode } from "react";

import { OFFICE_ICON_STROKE } from "./officeIconTokens";
import styles from "./officeSemanticIcon.module.css";

/** The one ribbon stroke width (officeIconTokens): not a number of this file's own. */
export const OFFICE_COMMAND_ICON_STROKE_WIDTH = OFFICE_ICON_STROKE;

interface CommandGlyphPart {
  role: "ink" | "ink-soft" | "accent";
  d: string;
  dash?: true;
}

export const OFFICE_COMMAND_GLYPHS = {
  "data.getData": [{ role: "ink", d: "M3 6c0-1.4 2.7-2.5 6-2.5s6 1.1 6 2.5-2.7 2.5-6 2.5-6-1.1-6-2.5z" }, { role: "ink", d: "M3 6v10c0 1.4 2.7 2.5 6 2.5M15 6v4M3 11c0 1.4 2.7 2.5 6 2.5" }, { role: "accent", d: "M18 12v8M15 17l3 3 3-3" }],
  "data.refresh": [{ role: "ink", d: "M19 12a7 7 0 1 1-2.1-5" }, { role: "accent", d: "M20.5 2.5V9H14" }],
  "data.refreshAll": [{ role: "ink", d: "M5 11a7 7 0 0 1 12-4.5M19 13a7 7 0 0 1-12 4.5" }, { role: "ink-soft", d: "M10 10h4v4h-4z" }, { role: "accent", d: "M17 2.5v4h-4M7 21.5v-4h4" }],
  "data.queriesConnections": [{ role: "ink", d: "M3 7c0-1.1 1.8-2 4-2s4 .9 4 2-1.8 2-4 2-4-.9-4-2zM3 7v6c0 1.1 1.8 2 4 2s4-.9 4-2V7" }, { role: "ink", d: "M11 10h4" }, { role: "ink-soft", d: "M4 19h16" }, { role: "accent", d: "M15 6h6v8h-6zM15 10h6M18 6v8" }],
  "data.filterAdvanced": [{ role: "ink", d: "M3 5h12l-4.5 5.5V16l-3 1.5v-7z" }, { role: "accent", d: "M16 13h6M16 17.5h6M18 11.5v3M20.5 16v3" }],
  "data.consolidate": [{ role: "ink", d: "M3 4h5v4H3zM3 16h5v4H3z" }, { role: "ink-soft", d: "M8 6h3v12H8M11 12h3" }, { role: "accent", d: "M14 9h7v6h-7zM14 12h7" }],
  "data.group": [{ role: "ink-soft", d: "M9 6h11M9 10h11M9 14h11M9 18h11" }, { role: "accent", d: "M6.5 5H4v14h2.5" }],
  "data.ungroup": [{ role: "ink-soft", d: "M9 6h11M9 10h11M9 14h11M9 18h11" }, { role: "ink", d: "M6.5 5H4v3.5M4 15.5V19h2.5" }, { role: "accent", d: "M2.5 10.5l3 3M5.5 10.5l-3 3" }],
  "data.showDetail": [{ role: "ink", d: "M3 4h6v6H3z" }, { role: "ink", d: "M12 7h9" }, { role: "ink-soft", d: "M6 10v7h3M12 12h9M12 17h9" }, { role: "accent", d: "M6 5.5v3M4.5 7h3" }],
  "data.hideDetail": [{ role: "ink", d: "M3 4h6v6H3z" }, { role: "ink", d: "M12 7h9" }, { role: "ink-soft", d: "M12 12h9M12 17h9", dash: true as const }, { role: "accent", d: "M4.5 7h3" }],
  "data.analyze": [{ role: "ink", d: "M4 20v-7M8 20V9M12 20v-4" }, { role: "accent", d: "M12 9a4 4 0 1 0 8 0a4 4 0 1 0 -8 0M19 12l3 3" }],
  "data.whatIf": [{ role: "ink", d: "M3 5h11v12H3zM3 9h11M3 13h11M7 5v12" }, { role: "accent", d: "M17 9a2.4 2.4 0 1 1 3.6 2c-.8.5-1.2 1-1.2 2M19.4 16.4v.4" }],
  "data.forecast": [{ role: "ink-soft", d: "M3 4v16h18" }, { role: "ink", d: "M5.5 15l3.5-4 3 2" }, { role: "accent", d: "M12 13l4-5 4.5-2.5", dash: true as const }],
  "data.subtotal": [{ role: "ink-soft", d: "M3 6h8M3 10h8M3 14h8" }, { role: "ink", d: "M3 19h18" }, { role: "accent", d: "M21 5h-6l3.5 4.5L15 14h6" }],
  "formula.insertFunction": [{ role: "ink", d: "M11 5c-2.2 0-3.2 1-3.2 3v11M4.5 11h6.5" }, { role: "accent", d: "M14 12l6 7M20 12l-6 7" }],
  "formula.recent": [{ role: "ink", d: "M4 12a8 8 0 1 0 16 0a8 8 0 1 0 -16 0" }, { role: "accent", d: "M12 7.5V12l3.5 2" }],
  "name.manager": [{ role: "ink", d: "M3 4h6l6 6-5.5 5.5L3 9z" }, { role: "ink", d: "M5.7 7.4a0.7 0.7 0 1 0 1.4 0a0.7 0.7 0 1 0 -1.4 0" }, { role: "accent", d: "M14 15.5h7M14 19h7M10 19h1.5" }],
  "name.define": [{ role: "ink", d: "M3 4h6l6 6-5.5 5.5L3 9z" }, { role: "ink", d: "M5.7 7.4a0.7 0.7 0 1 0 1.4 0a0.7 0.7 0 1 0 -1.4 0" }, { role: "accent", d: "M18 13v7M14.5 16.5h7" }],
  "name.useInFormula": [{ role: "ink", d: "M3 4h6l6 6-5.5 5.5L3 9z" }, { role: "ink", d: "M5.7 7.4a0.7 0.7 0 1 0 1.4 0a0.7 0.7 0 1 0 -1.4 0" }, { role: "accent", d: "M20.5 12.5c-1.7 0-2.5.8-2.5 2.4V21M15.5 16.5h5" }],
  "name.createFromSelection": [{ role: "ink-soft", d: "M3 4h10v8H3z", dash: true as const }, { role: "accent", d: "M12 13h5l4 4-3.5 3.5L12 15z" }],
  "trace.precedents": [{ role: "ink", d: "M3 7a1 1 0 1 0 2 0a1 1 0 1 0 -2 0" }, { role: "ink", d: "M3 17a1 1 0 1 0 2 0a1 1 0 1 0 -2 0" }, { role: "ink", d: "M5 7h4l3.5 5M5 17h4l3.5-5M12.5 12H16M14 10l2 2-2 2" }, { role: "accent", d: "M17 9h5v6h-5z" }],
  "trace.dependents": [{ role: "ink", d: "M7 12h3.5L14 7h5M10.5 12L14 17h5M17 5l2 2-2 2M17 15l2 2-2 2" }, { role: "accent", d: "M2 9h5v6H2z" }],
  "protect.sheet": [{ role: "ink", d: "M3 4h13v8M3 4v12h8M3 8h13M3 12h8M8 4v12" }, { role: "accent", d: "M14 15h7v6h-7zM15.5 15v-1.5a2 2 0 0 1 4 0V15" }],
  "protect.workbook": [{ role: "ink", d: "M5 3h11v9M5 3v14h6M8 3v14" }, { role: "accent", d: "M14 15h7v6h-7zM15.5 15v-1.5a2 2 0 0 1 4 0V15" }],
  "protect.encrypt": [{ role: "ink", d: "M4.5 16a3.5 3.5 0 1 0 7.0 0a3.5 3.5 0 1 0 -7.0 0" }, { role: "accent", d: "M10.5 13.5L20 4M17 7l2.5 2.5M14 10l2 2" }],
  "protect.allowRanges": [{ role: "ink", d: "M3 5h14v6M3 5v12h8M3 9h14M3 13h9M8 5v12M12.5 5v6" }, { role: "accent", d: "M13.5 20.5l1-3.5 5.5-5.5 2.5 2.5-5.5 5.5z" }],
  "protect.manage": [{ role: "ink", d: "M12 3l7 3v5c0 4.5-3 8-7 10-4-2-7-5.5-7-10V6z" }, { role: "accent", d: "M9 10h6M9 14h6M11 8.5v3M13.5 12.5v3" }],
  "protect.pause": [{ role: "ink", d: "M12 3l7 3v5c0 4.5-3 8-7 10-4-2-7-5.5-7-10V6z" }, { role: "accent", d: "M10.3 9v6M13.7 9v6" }],
  "scale.width": [{ role: "ink-soft", d: "M7 5h10v14H7z" }, { role: "accent", d: "M2 12h20M5 9l-3 3 3 3M19 9l3 3-3 3" }],
  "scale.height": [{ role: "ink-soft", d: "M5 7h14v10H5z" }, { role: "accent", d: "M12 2v20M9 5l3-3 3 3M9 19l3 3 3-3" }],
  "sparkline.line": [{ role: "ink", d: "M3 7h18v10H3z" }, { role: "accent", d: "M5.5 14l3-3 3 2 3.5-4 3 2" }],
  "sparkline.column": [{ role: "ink", d: "M3 7h18v10H3z" }, { role: "accent", d: "M7 15v-3M10.5 15V9.5M14 15v-4M17.5 15v-2" }],
  "view.customViews": [{ role: "ink", d: "M3 5h18v14H3zM3 9h18" }, { role: "accent", d: "M7 14c1.5-1.8 3-2.7 5-2.7s3.5.9 5 2.7c-1.5 1.8-3 2.7-5 2.7s-3.5-.9-5-2.7zM11.2 14a0.8 0.8 0 1 0 1.6 0a0.8 0.8 0 1 0 -1.6 0" }],
  "footnote.next": [{ role: "ink-soft", d: "M4 6h9M4 10h9" }, { role: "ink", d: "M4 15h5M4 18.5h9" }, { role: "accent", d: "M15 12h6M18.5 9.5L21 12l-2.5 2.5" }],
  "footnote.settings": [{ role: "ink-soft", d: "M4 6h9M4 10h9" }, { role: "ink", d: "M4 15h5M4 18.5h9" }, { role: "accent", d: "M15.5 9h6M15.5 14h6M17.5 7.5v3M19.5 12.5v3" }],
  "citation.insert": [{ role: "ink", d: "M4 7h4v4c0 2-1 3-3 3.5M10 7h4v4c0 2-1 3-3 3.5" }, { role: "accent", d: "M18.5 13v7M15 16.5h7" }],
  "citation.style": [{ role: "ink", d: "M4 7h4v4c0 2-1 3-3 3.5M10 7h4v4c0 2-1 3-3 3.5" }, { role: "accent", d: "M15.5 20.5l3-8.5 3 8.5M16.6 18h3.8" }],
  "citation.bibliography": [{ role: "ink", d: "M4 4h12a2 2 0 0 1 2 2v14H6a2 2 0 0 1-2-2z" }, { role: "accent", d: "M8 8.5h6M8 12h6M8 15.5h4" }],
  "citation.markAuthority": [{ role: "ink", d: "M4 7h4v4c0 2-1 3-3 3.5M10 7h4v4c0 2-1 3-3 3.5" }, { role: "accent", d: "M16.5 12.5v9M16.5 12.5h5.5l-1.5 2.2 1.5 2.3h-5.5" }],
  "caption.insert": [{ role: "ink", d: "M4 4h16v11H4z" }, { role: "ink-soft", d: "M6 13l4-4 3 3 2-2 3 3" }, { role: "accent", d: "M6 19.5h12" }],
  "caption.figureList": [{ role: "ink", d: "M3 4h7v6H3z" }, { role: "ink-soft", d: "M4.5 8.5l2-2 2 2M13 5.5h8M13 8.5h5" }, { role: "ink-soft", d: "M3 14h13M3 18h13" }, { role: "accent", d: "M19 14h2M19 18h2" }],
  "caption.tableList": [{ role: "ink", d: "M3 4h7v6H3zM3 7h7M6.5 4v6" }, { role: "ink-soft", d: "M13 5.5h8M13 8.5h5" }, { role: "ink-soft", d: "M3 14h13M3 18h13" }, { role: "accent", d: "M19 14h2M19 18h2" }],
  "comment.previous": [{ role: "ink", d: "M4 5h16v11h-9l-4 3.5V16H4z" }, { role: "accent", d: "M13.5 7.5l-3 3 3 3" }],
  "comment.next": [{ role: "ink", d: "M4 5h16v11h-9l-4 3.5V16H4z" }, { role: "accent", d: "M10.5 7.5l3 3-3 3" }],
  "change.previous": [{ role: "ink", d: "M6 3h9l4 4v14H6zM15 3v4h4" }, { role: "ink-soft", d: "M9 10h7M9 13h4" }, { role: "accent", d: "M15.5 17.5h-7M11 15l-2.5 2.5L11 20" }],
  "change.next": [{ role: "ink", d: "M6 3h9l4 4v14H6zM15 3v4h4" }, { role: "ink-soft", d: "M9 10h7M9 13h4" }, { role: "accent", d: "M8.5 17.5h7M13 15l2.5 2.5L13 20" }],
  "markup.display": [{ role: "ink", d: "M5 3h10l4 4v14H5zM15 3v4h4" }, { role: "accent", d: "M8 14c1.2-1.6 2.5-2.4 4-2.4s2.8.8 4 2.4c-1.2 1.6-2.5 2.4-4 2.4s-2.8-.8-4-2.4zM11.3 14a0.7 0.7 0 1 0 1.4 0a0.7 0.7 0 1 0 -1.4 0" }],
  "view.zoom100": [{ role: "ink", d: "M9.5 12.2c0-2.8 1-4.7 2.5-4.7s2.5 1.9 2.5 4.7-1 4.8-2.5 4.8-2.5-2-2.5-4.8z" }, { role: "ink", d: "M16 12.2c0-2.8 1-4.7 2.5-4.7S21 9.4 21 12.2 20 17 18.5 17 16 15 16 12.2z" }, { role: "accent", d: "M3.5 9.5l2.5-2V17" }],
  "link.action": [{ role: "ink", d: "M3 6h14v8h-6M3 6v8h4" }, { role: "accent", d: "M12 10l8.5 3.5-3.5 1.5L15.5 19z" }],
  "notes.page": [{ role: "ink", d: "M5 2.5h14v19H5z" }, { role: "ink-soft", d: "M7.5 14.5h9M7.5 18h6" }, { role: "accent", d: "M7.5 5h9v6h-9z" }],
  "notes.master": [{ role: "ink-soft", d: "M3 5.5v16h12" }, { role: "ink", d: "M6 2.5h14v16H6z" }, { role: "ink", d: "M8.5 13h9M8.5 16h9" }, { role: "accent", d: "M8.5 5h9v5h-9z" }],
  "notes.toggle": [{ role: "ink", d: "M3 4h18v10H3z" }, { role: "accent", d: "M3 17.5h18M3 20.5h11" }],
  "master.handout": [{ role: "ink", d: "M5 2.5h14v19H5z" }, { role: "accent", d: "M7.5 5.5h3.5v3H7.5zM13 5.5h3.5v3H13zM7.5 10.5h3.5v3H7.5zM13 10.5h3.5v3H13zM7.5 15.5h3.5v3H7.5zM13 15.5h3.5v3H13z" }],
  "window.new": [{ role: "ink", d: "M3 5h14v7M3 5v12h10M3 8.5h14" }, { role: "accent", d: "M19 13.5v7M15.5 17h7" }],
  "window.switch": [{ role: "ink", d: "M3 4h11v9H3zM3 7h11" }, { role: "accent", d: "M10 16v4h11v-9h-4M17 14h4" }],
  "comment.text": [{ role: "ink", d: "M4 4h16v12h-8l-4 4v-4H4z" }, { role: "accent", d: "M9 8h6M12 8v5" }],
  "image.extract": [{ role: "ink", d: "M3 8h9M3 8v12h13v-8" }, { role: "ink-soft", d: "M5 18l3.5-4 2.5 2.5 2-2 3 3.5" }, { role: "accent", d: "M14 10l7-7M16 3h5v5" }],
  "ocr.screenshot": [{ role: "ink", d: "M3 8V4h4M17 4h4v4M21 16v4h-4M7 20H3v-4" }, { role: "accent", d: "M8.5 9h7M12 9v7" }],
  "text.extract": [{ role: "ink", d: "M4 3h9l3 3v5M4 3v18h12v-2M13 3v3h3" }, { role: "ink-soft", d: "M7 10h6M7 13.5h4M7 17h4" }, { role: "accent", d: "M14 15h8M19.5 12.5L22 15l-2.5 2.5" }],
  "form.fill": [{ role: "ink", d: "M3 6h18v5H3zM3 14h9v5H3z" }, { role: "ink-soft", d: "M6 7.5v2" }, { role: "accent", d: "M14.5 21l.8-3 4.7-4.7 2.2 2.2-4.7 4.7z" }],
  "form.addField": [{ role: "ink", d: "M3 6h13v6H3z" }, { role: "ink-soft", d: "M6 8v2" }, { role: "accent", d: "M18.5 13.5v7M15 17h7" }],
  "form.editField": [{ role: "ink", d: "M3 4h18v5H3z" }, { role: "accent", d: "M5 14.5h14M5 19h14M9 13v3M15 17.5v3" }],
  "form.detect": [{ role: "ink-soft", d: "M3 5h13v5H3zM3 13h8v5H3z", dash: true as const }, { role: "accent", d: "M13.5 15a3.5 3.5 0 1 0 7.0 0a3.5 3.5 0 1 0 -7.0 0M19.5 17.5L22 20" }],
  "review.board": [{ role: "ink", d: "M3 4h18v16H3zM9 4v16M15 4v16" }, { role: "accent", d: "M4.8 7.5h2.4M10.8 7.5h2.4M10.8 11h2.4M16.8 7.5h2.4M16.8 11h2.4M16.8 14.5h2.4" }],
  "run.line": [{ role: "ink-soft", d: "M3 6h8M3 18h8" }, { role: "ink", d: "M3 12h7" }, { role: "accent", d: "M14 7l7 5-7 5z" }],
  "run.cell": [{ role: "ink", d: "M7.5 5H4v14h3.5" }, { role: "accent", d: "M10.5 8l8.5 4-8.5 4z" }],
  "view.sideBySide": [{ role: "ink", d: "M3 5h18v14H3z" }, { role: "ink-soft", d: "M5.5 9h4M14.5 9h4M5.5 12.5h4M14.5 12.5h4" }, { role: "accent", d: "M12 5v14" }],
  // PDF, Insert: More Comments -- two notes one behind the other, and that there are more under it
  "comment.more": [{ role: "ink-soft", d: "M8 4h13v9h-2.5" }, { role: "ink", d: "M3 8h13v9H9.5L6 20v-3H3z" }, { role: "accent", d: "M6.5 11l3 3 3-3" }],
  
  // page's outline is left open where the badge sits, so there is clear paper around the badge; two inner rules;
  // the badge alone in the accent. These are taken by the PDF ribbon's ICON NAME (`pdf.<name>`,
  // officeCommandGlyphForPdfIcon): one of its names is drawn on several buttons and menu rows, most without a control id.
  "pdf.convertEditable": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 14l1.7 6.5 1.8-5 1.8 5 1.7-6.5" }],
  "pdf.convertSpreadsheet": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 13.5h7v7h-7zM14.5 17h7M18 13.5v7" }],
  "pdf.convertPresentation": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 13.5h7v5h-7zM18 18.5V21M16 21h4" }],
  "pdf.convertText": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 14h7M18 14v7" }],
  "pdf.convertCad": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 13.5v7h7zM14.5 17.5h1.5M17.5 20.5V19" }],
  "pdf.convertImageOnly": [{ role: "ink", d: "M5 3h7.5l4 4v13H5z" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "accent", d: "M7 17l3-3.5 2.2 2.3 1.3-1.1 1.5 2.3M8.3 10.3a1 1 0 1 0 2 0a1 1 0 1 0 -2 0" }],
  
  // closing on each other; the page with one large text caret; the picture badge as large as the others; translate
  // as the two scripts, a Latin A and a three-stroke 文, with no page (it read clearest at 1x).
  "pdf.splitPages": [{ role: "ink", d: "M3 4h4l2.5 2.5V20H3z" }, { role: "ink-soft", d: "M7 4v2.5h2.5" }, { role: "ink", d: "M14.5 4h4L21 6.5V20h-6.5z" }, { role: "ink-soft", d: "M18.5 4v2.5H21" }, { role: "accent", d: "M12 3v18", dash: true as const }],
  "pdf.mergePages": [{ role: "ink", d: "M2.5 4H5l2.5 2.5V20h-5z" }, { role: "ink-soft", d: "M5 4v2.5h2.5" }, { role: "ink", d: "M16.5 4H19l2.5 2.5V20h-5z" }, { role: "ink-soft", d: "M19 4v2.5h2.5" }, { role: "accent", d: "M9 12h2.4M10 10.4l1.6 1.6-1.6 1.6M15 12h-2.4M14 10.4L12.4 12l1.6 1.6" }],
  "pdf.editContent": [{ role: "ink", d: "M5 3h7.5l4 4v13H5z" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "accent", d: "M9 9.5h4M11 9.5v8M9 17.5h4" }],
  "pdf.convertImage": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 13.5h7v7h-7zM15 19.5l2.5-3 3 3M19.2 15.6a.5 .5 0 1 0 1 0a.5 .5 0 1 0 -1 0" }],
  "pdf.translateDocument": [{ role: "ink", d: "M3 14.5l4-10 4 10M4.6 11h4.8" }, { role: "accent", d: "M12 11.5h9.5M19.5 11.5c-.8 4.2-3.6 7.3-7.5 8.8M14 14.2c1.6 3 4.2 5 7.5 6" }],
  // (third round) compress as two solid triangles closing on a thick rule, drawn to the 20px pixel grid.
  "pdf.compress": [{ role: "ink", d: "M5 3h7.5l4 4v13H5z" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink", d: "M7.8 12.7h6.6v.6H7.8z" }, { role: "accent", d: "M9.3 8h3.6l-1.8 2.3zM9.3 18h3.6l-1.8-2.3z" }],
  
  // page with a padlock in its corner, verify signatures as the page with a signature and a seal with a tick, and
  // continuous reading as three pages one under the other with the arrow down their side.
  "pdf.documentEncrypt": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M8 11h4.5M8 14.5h3" }, { role: "accent", d: "M14.5 15.5h7v5h-7zM16 15.5V14a2 2 0 0 1 4 0v1.5" }],
  "pdf.verifySignatures": [{ role: "ink", d: "M12 20H5V3h7.5l4 4v3.5" }, { role: "ink-soft", d: "M12.5 3v4h4" }, { role: "ink-soft", d: "M7.5 12.5c.9-1.4 1.8-1.4 2.2 0 .4 1.2 1.1 1.2 1.9-.4" }, { role: "accent", d: "M14.5 17a3.5 3.5 0 1 0 7 0a3.5 3.5 0 1 0 -7 0M16.4 17.1l1.1 1.1 2.2-2.4" }],
  "pdf.continuousReading": [{ role: "ink", d: "M3 3h12v4.5H3zM3 9.75h12v4.5H3zM3 16.5h12v4.5H3z" }, { role: "ink-soft", d: "M5.5 5.25h7M5.5 12h7M5.5 18.75h7" }, { role: "accent", d: "M19 4v15.5M17 17.5l2 2 2-2" }],
} satisfies Record<string, readonly CommandGlyphPart[]>;

export type OfficeCommandGlyphId = keyof typeof OFFICE_COMMAND_GLYPHS;

/**
 * The drawing for one of the PDF ribbon's own icon names (PdfHomeRibbonIconName), when it has been redrawn here;
 * null while it has not. The PDF ribbon's icon component asks with the switch on and draws its own when the answer
 * is null.
 */
export function officeCommandGlyphForPdfIcon(name: string): OfficeCommandGlyphId | null {
  const id = `pdf.${name}`;
  return Object.prototype.hasOwnProperty.call(OFFICE_COMMAND_GLYPHS, id) ? (id as OfficeCommandGlyphId) : null;
}

/** Semantic control id -> drawing. */
export const COMMAND_ICON_BY_CONTROL_ID: Readonly<Record<string, OfficeCommandGlyphId>> = Object.freeze({
  "XLSCTL.INSERT.SPARKLINE.LINE": "sparkline.line",
  "XLSCTL.INSERT.SPARKLINE.COLUMN": "sparkline.column",
  "XLSCTL.PAGE_LAYOUT.SCALE.WIDTH": "scale.width",
  "XLSCTL.PAGE_LAYOUT.SCALE.HEIGHT": "scale.height",
  "XLSCTL.FORMULAS.NAME.MANAGER": "name.manager",
  "XLSCTL.FORMULAS.NAME.DEFINE_MENU": "name.define",
  "XLSCTL.FORMULAS.AUDIT.PRECEDENTS": "trace.precedents",
  "XLSCTL.FORMULAS.AUDIT.DEPENDENTS": "trace.dependents",
  "XLSCTL.DATA.QUERY.GET_DATA_MENU": "data.getData",
  "XLSCTL.DATA.QUERY.REFRESH": "data.refresh",
  "XLSCTL.DATA.QUERY.REFRESH_ALL_MENU": "data.refreshAll",
  "XLSCTL.DATA.QUERY.QUERIES_CONNECTIONS": "data.queriesConnections",
  "XLSCTL.DATA.SORT.ADVANCED": "data.filterAdvanced",
  "XLSCTL.DATA.TOOLS.CONSOLIDATE": "data.consolidate",
  "XLSCTL.HOME.EDIT.ANALYZE_DATA": "data.analyze",
  "XLSCTL.DATA.WHAT_IF.MENU": "data.whatIf",
  "XLSCTL.DATA.FORECAST.DIALOG": "data.forecast",
  "XLSCTL.DATA.OUTLINE.GROUP_MENU": "data.group",
  "XLSCTL.DATA.OUTLINE.UNGROUP_MENU": "data.ungroup",
  "XLSCTL.DATA.OUTLINE.SUBTOTAL": "data.subtotal",
  "XLSCTL.REVIEW.PROTECT.SHEET": "protect.sheet",
  "XLSCTL.REVIEW.PROTECT.WORKBOOK": "protect.workbook",
  "XLSCTL.REVIEW.PROTECT.MANAGE_MENU": "protect.manage",
  "XLSCTL.REVIEW.PROTECT.PAUSE": "protect.pause",
  "DOCCTL.RIBBON.REVIEW.TRACK.DISPLAY": "markup.display",
  "PPTCTL.RIBBON.INSERT.ACTION": "link.action",
  "PPTCTL.RIBBON.VIEW.PRESENTATION.NOTES_PAGE": "notes.page",
  "PPTCTL.RIBBON.VIEW.MASTER.HANDOUT": "master.handout",
  "PPTCTL.RIBBON.VIEW.MASTER.NOTES": "notes.master",
  "PPTCTL.RIBBON.VIEW.SHOW.NOTES": "notes.toggle",
  "PPTCTL.RIBBON.VIEW.WINDOW.NEW": "window.new",
  "PPTCTL.RIBBON.VIEW.WINDOW.SWITCH": "window.switch",
  "PDFCTL.RIBBON.INSERT.MORE_COMMENTS": "comment.more",
  "PDFCTL.RIBBON.INSERT.TEXT_COMMENT": "comment.text",
  "PDFCTL.RIBBON.ANNOTATE.REVIEW_BOARD": "review.board",
  "PDFCTL.RIBBON.TOOLS.EXTRACT_TEXT": "text.extract",
  "PDFCTL.RIBBON.TOOLS.EXTRACT_IMAGES": "image.extract",
  "PDFCTL.RIBBON.TOOLS.SCREENSHOT_TEXT": "ocr.screenshot",
  "PDFCTL.RIBBON.TOOLS.FILL_FORM": "form.fill",
  "PDFCTL.RIBBON.TOOLS.ADD_FORM_FIELD": "form.addField",
  "PDFCTL.RIBBON.TOOLS.EDIT_FORM_FIELD": "form.editField",
  "PDFCTL.RIBBON.TOOLS.DETECT_FIELDS": "form.detect",
});






export const COMMAND_ICON_BY_TEST_ID: Readonly<Record<string, OfficeCommandGlyphId>> = Object.freeze({
  "spreadsheet-ribbon-insert-function": "formula.insertFunction", // sheet; shares control id XLSCTL.FORMULAS.INSERT_FUNCTION
  "spreadsheet-ribbon-function-recent": "formula.recent", // sheet; shares control id XLSCTL.FORMULAS.INSERT_FUNCTION
  "spreadsheet-ribbon-use-in-formula": "name.useInFormula", // sheet; no control id
  "spreadsheet-ribbon-create-from-selection": "name.createFromSelection", // sheet; no control id
  "spreadsheet-ribbon-data-show-detail": "data.showDetail", // sheet; no control id
  "spreadsheet-ribbon-data-hide-detail": "data.hideDetail", // sheet; no control id
  "spreadsheet-ribbon-review-encrypt-with-password": "protect.encrypt", // sheet; no control id
  "spreadsheet-ribbon-review-allow-edit-ranges": "protect.allowRanges", // sheet; no control id
  "spreadsheet-ribbon-view-custom-views": "view.customViews", // sheet; no control id
  "document-toolbar-ribbon-references-next-footnote": "footnote.next", // doc; no control id
  "document-toolbar-ribbon-references-footnote-settings": "footnote.settings", // doc; no control id
  "document-toolbar-ribbon-references-citation": "citation.insert", // doc; no control id
  "document-toolbar-ribbon-references-citation-style": "citation.style", // doc; no control id
  "document-toolbar-ribbon-references-bibliography": "citation.bibliography", // doc; no control id
  "document-toolbar-ribbon-references-caption": "caption.insert", // doc; no control id
  "document-toolbar-ribbon-references-figure-list": "caption.figureList", // doc; no control id
  "document-toolbar-ribbon-references-table-list": "caption.tableList", // doc; no control id
  "document-toolbar-ribbon-references-mark-authority": "citation.markAuthority", // doc; no control id
  "document-toolbar-ribbon-comment-previous": "comment.previous", // doc; shares control id review.comments
  "document-toolbar-ribbon-comment-next": "comment.next", // doc; shares control id review.comments
  "document-toolbar-ribbon-previous-change": "change.previous", // doc; shares control id review.previousChange
  "document-toolbar-ribbon-next-change": "change.next", // doc; shares control id review.nextChange
  "document-toolbar-ribbon-zoom-100": "view.zoom100", // doc; no control id
  "code-run-selection-or-line": "run.line", // code; no control id
  "code-run-cell": "run.cell", // code; no control id
  "code-view-new-window": "window.new", // code; no control id
  "code-view-side-by-side": "view.sideBySide", // code; no control id
});

export function officeCommandGlyphFor(controlId: string | undefined, testId: string | undefined): OfficeCommandGlyphId | null {
  // The test id first: where two commands share a control id, the test id is the one that tells them apart.
  return (testId ? COMMAND_ICON_BY_TEST_ID[testId] : undefined) ?? (controlId ? COMMAND_ICON_BY_CONTROL_ID[controlId] : undefined) ?? null;
}

export function OfficeCommandIcon({ glyph, size = 24 }: { glyph: OfficeCommandGlyphId; size?: number }) {
  return (
    <svg
      aria-hidden="true"
      className={`docs-home-icon ${styles.root}`}
      data-office-command-icon={glyph}
      data-office-icon-state="default"
      fill="none"
      focusable="false"
      height={size}
      strokeLinecap="round"
      strokeLinejoin="round"
      strokeWidth={OFFICE_COMMAND_ICON_STROKE_WIDTH}
      style={{ "--office-icon-size": `${size}px` } as CSSProperties}
      viewBox="0 0 24 24"
      width={size}
      xmlns="http://www.w3.org/2000/svg"
    >
      {(OFFICE_COMMAND_GLYPHS[glyph] as readonly CommandGlyphPart[]).map((part, index) => (
        <path key={index} d={part.d} data-office-icon-role={part.role} strokeDasharray={part.dash ? "2 2" : undefined} />
      ))}
    </svg>
  );
}






export function commandIcon(controlId: string | undefined, testId: string | undefined, given: ReactNode): ReactNode {
  return given;
}
