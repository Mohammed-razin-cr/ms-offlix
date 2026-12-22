"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { memo, useEffect, useState } from "react";
import type { PDFDocumentProxy } from "pdfjs-dist";

import { renderPdfHeldPagePreview } from "../../../../../lib/pdf/held-page-import-preview";

/**
 * The thumbnail of a page that is not in the file yet: the picture a page
 * held for Save is shown by, the page a copy copies (drawn small from the
 * open file, as the page view draws it), or a blank sheet of the page's shape.
 */
export const PdfPendingPageThumb = memo(function PdfPendingPageThumb({
  pdfDoc,
  image,
  copyOfPage,
  pageWidth,
  pageHeight,
  width,
}: {
  pdfDoc: PDFDocumentProxy | null;
  /** A held page's own picture. */
  image?: string;
  /** The page of the open file a copy shows. */
  copyOfPage?: number;
  pageWidth: number;
  pageHeight: number;
  /** The thumbnail's width in CSS px. */
  width: number;
}) {
  const [drawn, setDrawn] = useState<{ of: string; image: string } | null>(null);
  const of = image || !copyOfPage || !pdfDoc ? null : `${pdfDoc.fingerprints?.[0] ?? ""}:${copyOfPage}`;
  useEffect(() => {
    if (!of || !pdfDoc || !copyOfPage) return;
    let cancelled = false;
    void (async () => {
      try {
        const source = await pdfDoc.getPage(copyOfPage);
        const base = source.getViewport({ scale: 1 });
        const preview = await renderPdfHeldPagePreview(source, Math.min(1, (width * 2) / Math.max(1, base.width)));
        if (!cancelled) setDrawn({ of, image: preview.image });
      } catch {
        // The sheet stands, as a blank page's does.
        if (!cancelled) setDrawn(null);
      }
    })();
    return () => {
      cancelled = true;
    };
  }, [copyOfPage, of, pdfDoc, width]);
  const shown = image ?? (drawn && drawn.of === of ? drawn.image : undefined);
  const height = Math.max(1, Math.round((width * pageHeight) / Math.max(1, pageWidth)));
  return shown ? (
    // eslint-disable-next-line @next/next/no-img-element -- a page drawn in this tab
    <img
      src={shown}
      alt=""
      draggable={false}
      data-testid="pdf-thumb-pending-image"
      style={{ display: "block", width, height, objectFit: "contain" }}
    />
  ) : (
    <span
      aria-hidden
      data-testid="pdf-thumb-pending-blank"
      style={{ display: "block", width, height, background: "#fff" }}
    />
  );
});
