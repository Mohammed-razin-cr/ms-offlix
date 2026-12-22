/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Part of the PDF native rewriting engine, a free compiled component of MR
// Office and not open source. Without it a page's native records are kept as
// each read gives them: one copy per version held, nothing shared.

export function sharePdfNativeTransactionRecords(_content: unknown): void {}

export function sharePagePdfNativeTransactionRecords<T>(page: T): T {
  return page;
}

export function createSharingPdfNativeTransactionsRef<T>(initial: T): { current: T } {
  return { current: initial };
}
