/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The thumbnail rail lists what the reader shows, in the order it reads: the
 * file's pages, and between them the pages that are not in the file yet (a
 * blank or a copy of a page kept in the page's record, a page imported and
 * held for Save). Listed by file pages only, a document read "5 pages" over
 * four thumbnails, and the fifth could not be reached or removed from the rail.
 */
export type PdfThumbnailRailPendingKind = "held-import" | "copy" | "blank";

export interface PdfThumbnailRailPending<I> {
  page: I;
  /** Its place among the pages shown, from 1 (what Go to Page takes). */
  ordinal: number;
  kind: PdfThumbnailRailPendingKind;
}

type PendingPage = { id: string; copyOfPage?: number; image?: string };
type VisibleItem =
  | { kind: "original"; page: { pageNumber: number } }
  | { kind: "inserted"; page: PendingPage };
type InsertedPageOf<T extends VisibleItem> = Extract<T, { kind: "inserted" }>["page"];

export function pdfThumbnailRailPendingKind(page: PendingPage): PdfThumbnailRailPendingKind {
  if (page.id.startsWith("held-import-") || page.image) return "held-import";
  return page.copyOfPage ? "copy" : "blank";
}

/**
 * The pages not in the file yet, by the file page each follows in the reading
 * order (`front`: before the first file page).
 */
export function pdfThumbnailRailPending<T extends VisibleItem>(
  visiblePageItems: ReadonlyArray<T>,
): {
  front: PdfThumbnailRailPending<InsertedPageOf<T>>[];
  after: Map<number, PdfThumbnailRailPending<InsertedPageOf<T>>[]>;
  count: number;
} {
  type I = InsertedPageOf<T>;
  const front: PdfThumbnailRailPending<I>[] = [];
  const after = new Map<number, PdfThumbnailRailPending<I>[]>();
  let bucket = front;
  let count = 0;
  visiblePageItems.forEach((item, index) => {
    if (item.kind === "original") {
      bucket = [];
      after.set(item.page.pageNumber, bucket);
      return;
    }
    count += 1;
    bucket.push({ page: item.page as I, ordinal: index + 1, kind: pdfThumbnailRailPendingKind(item.page) });
  });
  return { front, after, count };
}
