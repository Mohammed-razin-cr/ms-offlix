/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export interface ManagedObjectPageFrame {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

const FRAME_RE = /^\[\[MRNOTE_NATIVE_(?:TABLE|CHART|SMARTART)_V1\|upsert\|[^|]{1,400}\|(?:auto|0|90|180|270)\|([0-9.]{1,20}),([0-9.]{1,20}),([0-9.]{1,20}),([0-9.]{1,20})\|/;

/** The frame a saved directive draws its object at, or null (none, a
 * delete, or a directive of another shape). */
export function managedObjectPageFrame(directive: string | null | undefined): ManagedObjectPageFrame | null {
  if (!directive) return null;
  const match = FRAME_RE.exec(directive);
  if (!match) return null;
  const [x, y, width, height] = match.slice(1, 5).map(Number);
  if (![x, y, width, height].every(Number.isFinite) || !(width > 0) || !(height > 0)) return null;
  return { x, y, width, height };
}

/** Two frames of one object, saved and drawn (rounding aside). */
export function sameManagedObjectFrame(a: ManagedObjectPageFrame, b: ManagedObjectPageFrame): boolean {
  return Math.abs(a.x - b.x) < 0.004 && Math.abs(a.y - b.y) < 0.004 &&
    Math.abs(a.width - b.width) < 0.004 && Math.abs(a.height - b.height) < 0.004;
}

/**
 * Whether the page draws the object at `drawn` as the revision that saved it
 * at `saved`. The table writer grows a table down when its rows need more
 * than its frame (managed_table.py), so `grows` takes a drawing taller than
 * what was saved; its top, sides and width still say which it is.
 */
export function managedObjectDrawnAs(
  saved: ManagedObjectPageFrame,
  drawn: ManagedObjectPageFrame,
  grows = false,
): boolean {
  if (!grows) return sameManagedObjectFrame(saved, drawn);
  return Math.abs(saved.x - drawn.x) < 0.004 && Math.abs(saved.y - drawn.y) < 0.004 &&
    Math.abs(saved.width - drawn.width) < 0.004 && drawn.height > saved.height - 0.004 &&
    drawn.height < saved.height * 2 + 0.02;
}

/** pdf.js OPS codes (pdfjs-dist 5). */
const OP = { dependency: 1, beginMarkedContent: 69, paintFormXObjectBegin: 74, paintFormXObjectEnd: 75, beginGroup: 76 } as const;

interface PdfDrawnFrameViewport {
  readonly width: number;
  readonly height: number;
  convertToViewportRectangle(rect: number[]): number[];
}

function numbers(value: unknown, count: number): number[] | null {
  if (!value || typeof value !== "object") return null;
  const list = Array.from({ length: count }, (_, index) => Number((value as Record<number, unknown>)[index]));
  return list.every(Number.isFinite) ? list : null;
}

/**
 * Where a page as drawn holds the tables, charts and SmartArt MRAI wrote
 * into it: each is a Form XObject drawn at the page's own level whose
 * content is one `/MRAIObject BMC ... EMC` (managed_object_content.py), its
 * /Matrix mapping its /BBox onto the object's rectangle. Read from the
 * page's operator list, in page fractions of `viewport` (as displayed,
 * origin top-left): what the canvas shows, whatever has been saved since.
 */
export function pdfManagedObjectDrawnFrames(
  fnArray: ArrayLike<number>,
  argsArray: ArrayLike<unknown>,
  viewport: PdfDrawnFrameViewport,
): ManagedObjectPageFrame[] {
  return pdfManagedObjectForms(fnArray, argsArray, viewport).map((form) => form.frame);
}

/** An object's form in a page's operator list: its frame, and the operations
 * that draw it (first to last, inclusive). */
export interface PdfManagedObjectForm {
  readonly begin: number;
  readonly end: number;
  readonly frame: ManagedObjectPageFrame;
}

export function pdfManagedObjectForms(
  fnArray: ArrayLike<number>,
  argsArray: ArrayLike<unknown>,
  viewport: PdfDrawnFrameViewport,
): PdfManagedObjectForm[] {
  const forms: PdfManagedObjectForm[] = [];
  let depth = 0;
  for (let index = 0; index < fnArray.length; index += 1) {
    const fn = fnArray[index];
    if (fn === OP.paintFormXObjectEnd) { depth = Math.max(0, depth - 1); continue; }
    if (fn !== OP.paintFormXObjectBegin) continue;
    depth += 1;
    if (depth !== 1) continue;
    let first = index + 1;
    while (first < fnArray.length && fnArray[first] === OP.dependency) first += 1;
    if (fnArray[first] !== OP.beginMarkedContent) continue;
    const tag = (argsArray[first] as unknown[] | null)?.[0] as { name?: unknown } | string | null | undefined;
    if ((typeof tag === "string" ? tag : tag?.name) !== "MRAIObject") continue;
    const args = argsArray[index] as unknown[] | null;
    const matrix = numbers(args?.[0], 6);
    const group = fnArray[index - 1] === OP.beginGroup
      ? (argsArray[index - 1] as Array<{ bbox?: unknown }> | null)?.[0]?.bbox : undefined;
    const box = numbers(args?.[1], 4) ?? numbers(group, 4);
    if (!matrix || !box) continue;
    const [a, b, c, d, e, f] = matrix;
    const xs = [box[0], box[2]];
    const ys = [box[1], box[3]];
    const points = xs.flatMap((x) => ys.map((y) => [a * x + c * y + e, b * x + d * y + f]));
    const [vx1, vy1, vx2, vy2] = viewport.convertToViewportRectangle([
      Math.min(...points.map((point) => point[0])), Math.min(...points.map((point) => point[1])),
      Math.max(...points.map((point) => point[0])), Math.max(...points.map((point) => point[1])),
    ]);
    if (!(viewport.width > 0) || !(viewport.height > 0)) continue;
    let end = index + 1;
    for (let nested = 1; end < fnArray.length; end += 1) {
      if (fnArray[end] === OP.paintFormXObjectBegin) nested += 1;
      else if (fnArray[end] === OP.paintFormXObjectEnd && --nested === 0) break;
    }
    forms.push({
      begin: index,
      end,
      frame: {
        x: Math.min(vx1, vx2) / viewport.width,
        y: Math.min(vy1, vy2) / viewport.height,
        width: Math.abs(vx2 - vx1) / viewport.width,
        height: Math.abs(vy2 - vy1) / viewport.height,
      },
    });
  }
  return forms;
}

/** What a page's canvas holds of the objects made here: drawn, and left out
 * of the drawing for the layers (which draw them, or have taken them out). */
export interface PdfPageObjectDrawing {
  readonly drawn: readonly ManagedObjectPageFrame[];
  readonly omitted: readonly ManagedObjectPageFrame[];
}








export function pdfPageOmission(
  fnArray: ArrayLike<number>,
  argsArray: ArrayLike<unknown>,
  viewport: PdfDrawnFrameViewport,
  omit: { readonly frames: readonly ManagedObjectPageFrame[]; readonly decorationRanges: ReadonlyArray<{ readonly begin: number; readonly end: number }> },
): { readonly filter: (index: number) => boolean; readonly frames: readonly ManagedObjectPageFrame[] } | null {
  const forms = omit.frames.length === 0 ? [] : pdfManagedObjectForms(fnArray, argsArray, viewport)
    .filter((form) => omit.frames.some((frame) => managedObjectDrawnAs(frame, form.frame, true)));
  const ranges = [...forms, ...omit.decorationRanges];
  if (ranges.length === 0) return null;
  return {
    // A font or a picture is waited for where it is first used: skipped with
    // the form, whatever else of the page uses it would be drawn without it.
    filter: (index) => fnArray[index] === OP.dependency ||
      !ranges.some((range) => index >= range.begin && index <= range.end),
    frames: forms.map((form) => form.frame),
  };
}
