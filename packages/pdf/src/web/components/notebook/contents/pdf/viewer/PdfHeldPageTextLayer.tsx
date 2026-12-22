"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { memo, useLayoutEffect, useRef } from "react";

import { renderOcrTextLayer, type PdfOcrRun } from "../../../../../lib/pdf/ocr-text-layer";

/**
 * The words of a page held for Save (imported, or set in place of a page,
 * with AutoSave off), over its picture.
 *
 * Such a page is not in the file yet, so the reader has no pdf.js page of it
 * and showed a picture alone: nothing on it could be selected or copied until
 * Save. Its text runs come with the picture (lib/pdf/held-page-import-preview)
 * and are laid out as a scanned page's recognised text is
 * (lib/pdf/ocr-text-layer): invisible spans where the page draws them.
 *
 * It is not one of the reader's own text layers (`data-pdf-text-layer`):
 * those are keyed to pages of the file, and what is made from a selection in
 * one (a highlight, a note) is written to that page. A selection here is
 * selected and copied, and offers no mark.
 *
 * The layer fills the box the picture is drawn in (its parent), fitted and
 * centred there as `object-fit: contain` places the picture; `pageWidth` and
 * `pageHeight` are the held page's own size, and `sizeKey` changes whenever
 * the box may have changed size (the reader's scale).
 */
export const PdfHeldPageTextLayer = memo(function PdfHeldPageTextLayer({
  runs,
  pageWidth,
  pageHeight,
  sizeKey,
}: {
  runs: ReadonlyArray<PdfOcrRun>;
  pageWidth: number;
  pageHeight: number;
  sizeKey: number | string;
}) {
  const ref = useRef<HTMLDivElement | null>(null);
  useLayoutEffect(() => {
    const layer = ref.current;
    const box = layer?.parentElement;
    if (!layer || !box || !(pageWidth > 0) || !(pageHeight > 0)) return;
    const fit = Math.min(box.clientWidth / pageWidth, box.clientHeight / pageHeight);
    // (A box not laid out -- jsdom, a hidden page -- keeps the page's own size.)
    const layerWidth = pageWidth * (fit > 0 ? fit : 1);
    const layerHeight = pageHeight * (fit > 0 ? fit : 1);
    layer.style.left = `${fit > 0 ? (box.clientWidth - layerWidth) / 2 : 0}px`;
    layer.style.top = `${fit > 0 ? (box.clientHeight - layerHeight) / 2 : 0}px`;
    layer.style.width = `${layerWidth}px`;
    layer.style.height = `${layerHeight}px`;
    renderOcrTextLayer(layer, runs, layerWidth, layerHeight);
  }, [runs, pageWidth, pageHeight, sizeKey]);
  if (runs.length === 0) return null;
  return (
    <div
      ref={ref}
      data-pdf-held-text-layer=""
      data-testid="pdf-held-page-text-layer"
      className="pdf-viewer__held-text-layer"
    />
  );
});
