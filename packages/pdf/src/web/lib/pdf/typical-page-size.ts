/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export interface PdfPageSize {
  width: number;
  height: number;
}

/** How much larger or smaller (on a side) a page must be to stand out. */
export const PDF_STAND_OUT_FACTOR = 3;
/** The share of pages a size may have and still be a stand-out. */
export const PDF_STAND_OUT_MAX_SHARE = 0.1;

export interface PdfTypicalPageSize extends PdfPageSize {
  /** Pages of each size, keyed as `sizeKey` keys them. */
  readonly counts: ReadonlyMap<string, number>;
  readonly total: number;
}

function sizeKey(size: PdfPageSize): string {
  return `${Math.round(size.width)}x${Math.round(size.height)}`;
}

function usable(size: PdfPageSize): boolean {
  return (
    Number.isFinite(size.width) &&
    Number.isFinite(size.height) &&
    size.width > 0 &&
    size.height > 0
  );
}

/** The size most pages have (the earliest such size on a tie); null with none. */
export function typicalPageSize(
  sizes: readonly PdfPageSize[],
): PdfTypicalPageSize | null {
  const counts = new Map<string, number>();
  const first = new Map<string, PdfPageSize>();
  let total = 0;
  for (const size of sizes) {
    if (!usable(size)) continue;
    const key = sizeKey(size);
    counts.set(key, (counts.get(key) ?? 0) + 1);
    if (!first.has(key)) first.set(key, size);
    total += 1;
  }
  let best: string | null = null;
  for (const [key, count] of counts) {
    if (best === null || count > counts.get(best)!) best = key;
  }
  if (best === null) return null;
  const size = first.get(best)!;
  return { width: size.width, height: size.height, counts, total };
}

/**
 * The size an automatic fit takes for a page of `size`: the document's
 * typical size when the page stands out from it, else the page's own.
 */
export function automaticFitSize(
  size: PdfPageSize,
  typical: PdfTypicalPageSize | null,
): PdfPageSize {
  if (!typical || !usable(size) || typical.total < 2) return size;
  const ratio = Math.max(
    size.width / typical.width,
    typical.width / size.width,
    size.height / typical.height,
    typical.height / size.height,
  );
  if (ratio < PDF_STAND_OUT_FACTOR) return size;
  const share = (typical.counts.get(sizeKey(size)) ?? 0) / typical.total;
  if (share >= PDF_STAND_OUT_MAX_SHARE) return size;
  return { width: typical.width, height: typical.height };
}
