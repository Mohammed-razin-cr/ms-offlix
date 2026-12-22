/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whether the page is laid out by WebKit (Safari, and every iOS browser).
 * The same rule as lib/spreadsheet/native-text-layout webKitLayoutEngine,
 * for code that must not import the worksheet's text layout.
 */
export function isWebKitEngine(userAgent: string = typeof navigator === "undefined" ? "" : navigator.userAgent): boolean {
  if (/\b(CriOS|FxiOS|EdgiOS)\//.test(userAgent)) return true;
  return /AppleWebKit\/\d/.test(userAgent) && /\bVersion\/\d[^ ]* (Mobile\/\S+ )?Safari\//.test(userAgent) && !/\b(Chrome|Chromium|Edg|OPR)\//.test(userAgent);
}
