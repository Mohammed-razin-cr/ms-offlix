/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Which of the reader's highlights, shapes, stamps and signatures a page's
 * canvas already draws.
 *
 * The reader paints one itself until the PDF holds it; pdf.js then paints it
 * with the page. Both showed for the moment between the page's new drawing
 * and the window's word that the revision was ready: a wash over a wash is
 * darker, a signature over itself heavier. What the canvas draws is read
 * from the page's own annotations as it is drawn.
 */

/** A box in page percent, as displayed (origin top-left). */
export interface PdfMarkupBox {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** What of the page's an annotation is: a text markup, or a shape, a stamp
 * or a signature placed on it. */
export interface PdfPaintedBox extends PdfMarkupBox {
  readonly kind: "markup" | "shape" | "stamp";
}

const KIND_OF_SUBTYPE: Readonly<Record<string, PdfPaintedBox["kind"] | undefined>> = {
  Highlight: "markup", Underline: "markup", StrikeOut: "markup", Squiggly: "markup",
  Square: "shape", Circle: "shape", Line: "shape", Polygon: "shape", PolyLine: "shape",
  Stamp: "stamp",
};

/** The boxes of those among a page's annotations (pdf.js's). */
export function pdfPaintedMarkupBoxes(
  annotations: readonly unknown[],
  viewport: { readonly width: number; readonly height: number; convertToViewportRectangle(rect: number[]): number[] },
): PdfPaintedBox[] {
  if (!(viewport.width > 0) || !(viewport.height > 0)) return [];
  return annotations.flatMap((entry) => {
    const { subtype, rect } = (entry ?? {}) as { subtype?: unknown; rect?: unknown };
    const kind = typeof subtype === "string" ? KIND_OF_SUBTYPE[subtype] : undefined;
    if (!kind || !Array.isArray(rect) || rect.length !== 4) return [];
    const [x1, y1, x2, y2] = viewport.convertToViewportRectangle(rect.map(Number));
    if (![x1, y1, x2, y2].every(Number.isFinite)) return [];
    return [{
      kind,
      x: (Math.min(x1, x2) / viewport.width) * 100,
      y: (Math.min(y1, y2) / viewport.height) * 100,
      width: (Math.abs(x2 - x1) / viewport.width) * 100,
      height: (Math.abs(y2 - y1) / viewport.height) * 100,
    }];
  });
}

/** How far a drawn markup's edges may stand from its highlight's (percent):
 * the file's box holds the line's full height, the reader's its glyphs'. */
const EDGE_PERCENT = 1.2;

/** The highlights among `highlights` that `painted` draws: each drawn markup
 * stands for one of them, so one laid over another still shows. */
export function pdfPaintedHighlightIds(
  highlights: ReadonlyArray<{ readonly id: string; readonly rects: readonly PdfMarkupBox[]; readonly nativeMarkup?: unknown }>,
  painted: readonly PdfPaintedBox[],
  kind: PdfPaintedBox["kind"] = "markup",
): ReadonlySet<string> {
  const ids = new Set<string>();
  const free = painted.filter((box) => box.kind === kind);
  if (free.length === 0) return ids;
  // One the file is known to hold is the one drawn.
  const ordered = [...highlights.filter((entry) => entry.nativeMarkup), ...highlights.filter((entry) => !entry.nativeMarkup)];
  for (const { id, rects } of ordered) {
    if (rects.length === 0) continue;
    const left = Math.min(...rects.map((rect) => rect.x));
    const top = Math.min(...rects.map((rect) => rect.y));
    const right = Math.max(...rects.map((rect) => rect.x + rect.width));
    const bottom = Math.max(...rects.map((rect) => rect.y + rect.height));
    const at = free.findIndex((box) => Math.abs(box.x - left) < EDGE_PERCENT && Math.abs(box.y - top) < EDGE_PERCENT &&
      Math.abs(box.x + box.width - right) < EDGE_PERCENT && Math.abs(box.y + box.height - bottom) < EDGE_PERCENT);
    if (at < 0) continue;
    free.splice(at, 1);
    ids.add(id);
  }
  return ids;
}







export function hidePaintedHighlights(page: ParentNode, painted: readonly PdfPaintedBox[]): void {
  if (painted.length === 0) return;
  // A shape, stamp or signature says what it is and where
  // (`data-pdf-own-paint`: kind, then x,y,width,height).
  for (const kind of ["shape", "stamp"] as const) {
    const nodes = [...page.querySelectorAll<HTMLElement | SVGElement>(`[data-pdf-own-paint^="${kind} "]`)];
    const own = nodes.map((node, index) => {
      const [x, y, width, height] = node.getAttribute("data-pdf-own-paint")!.slice(kind.length + 1).split(",").map(Number);
      return { id: String(index), rects: [{ x, y, width, height }] };
    });
    for (const id of pdfPaintedHighlightIds(own, painted, kind)) nodes[Number(id)].style.opacity = "0";
  }
  const washes = new Map<string, { id: string; rects: PdfMarkupBox[]; nativeMarkup: boolean; nodes: HTMLElement[] }>();
  for (const node of page.querySelectorAll<HTMLElement>(".pdf-viewer__highlight-rect[data-highlight-id]")) {
    const id = node.dataset.highlightId!;
    const entry = washes.get(id) ?? { id, rects: [], nativeMarkup: node.dataset.nativeTextMarkup !== undefined, nodes: [] };
    entry.nodes.push(node);
    entry.rects.push({ x: parseFloat(node.style.left), y: parseFloat(node.style.top),
      width: parseFloat(node.style.width), height: parseFloat(node.style.height) });
    washes.set(id, entry);
  }
  for (const id of pdfPaintedHighlightIds([...washes.values()], painted)) {
    for (const node of washes.get(id)!.nodes) node.style.opacity = "0";
  }
}
