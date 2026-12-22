/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A face name a workbook states, as the sheet's CSS names it: always inside
 * double quotes, as a literal family name, never as CSS syntax.
 *
 * The characters that could end the quoted string or the declaration (quotes,
 * backslash, semicolon, braces, angle brackets) are dropped; everything else
 * is kept as the file wrote it, parentheses included. A name such as
 * "Var(--ff-mono)" (a web page's CSS pasted into Excel) is a face Windows
 * Excel lacks and draws in Arial (excelWindowsDrawnFaces, by the name as
 * written; the API's writer reads it the same way). Stripped to
 * "Var--ff-mono" it was a different, unknown name: its rows were fitted to
 * the browser's line box for a stand-in (24 px where Excel's are 22),
 * R519-X22's 13 pt cells printing 35 pages for Excel's 30. Quoted, the
 * parentheses are only characters of the name: CSS never reads them as a
 * var() or any other function.
 */
export function spreadsheetFileFaceName(name: string, limit = 200): string {
  return name.replace(/["'\\;{}<>]/g, "").slice(0, limit).trim();
}

/** The face as one quoted CSS family, or undefined when nothing is left. */
export function spreadsheetFileFaceCss(name: string | null | undefined): string | undefined {
  const face = typeof name === "string" ? spreadsheetFileFaceName(name.trim()) : "";
  return face ? `"${face}"` : undefined;
}
