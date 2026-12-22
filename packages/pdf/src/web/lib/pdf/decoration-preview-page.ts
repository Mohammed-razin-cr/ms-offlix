/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** pdf.js OPS codes used here (pdfjs-dist 5, checked by the unit test). */
const OP = {
  dependency: 1,
  setGState: 9,
  save: 10,
  restore: 11,
  transform: 12,
  beginMarkedContent: 69,
  beginMarkedContentProps: 70,
  endMarkedContent: 71,
  paintFormXObjectBegin: 74,
  paintFormXObjectEnd: 75,
  beginAnnotation: 80,
  endAnnotation: 81,
} as const;

/** Operations that only set state: allowed outside an artifact. */
const STATE_ONLY = new Set<number>([
  OP.dependency,
  2, 3, 4, 5, 6, 7, 8, // line width, cap, join, miter, dash, intent, flatness
  OP.setGState,
  OP.save,
  OP.restore,
  OP.transform,
  31, 32, // beginText, endText
  33, 34, 35, 36, 37, 38, 39, 40, 41, 42, 43, // text state and positioning
  50, 51, 52, 53, 54, 55, 56, 57, 58, 59, 60, 61, // colour spaces and colours
  92, 93, // stroke / fill transparent
]);

interface FormRange {
  readonly begin: number;
  readonly end: number;
}

/**
 * The index ranges (paintFormXObjectBegin..End, inclusive) of the MRNote
 * decoration forms in a page's operator list, in order; empty when the page
 * has none.
 */
export function pdfManagedDecorationFormRanges(
  fnArray: ArrayLike<number>,
  argsArray: ArrayLike<unknown>,
): FormRange[] {
  const ranges: FormRange[] = [];
  let annotationDepth = 0;
  let index = 0;
  while (index < fnArray.length) {
    const fn = fnArray[index];
    if (fn === OP.beginAnnotation) annotationDepth += 1;
    else if (fn === OP.endAnnotation) annotationDepth = Math.max(0, annotationDepth - 1);
    if (fn !== OP.paintFormXObjectBegin) {
      index += 1;
      continue;
    }
    // A page-level form: read it to its matching end.
    const begin = index;
    let depth = 1;
    const marks: boolean[] = [];
    let ours = annotationDepth === 0;
    let paintsInArtifact = false;
    index += 1;
    for (; index < fnArray.length && depth > 0; index += 1) {
      const op = fnArray[index];
      if (op === OP.paintFormXObjectBegin) depth += 1;
      else if (op === OP.paintFormXObjectEnd) {
        depth -= 1;
        if (depth === 0) break;
      }
      const inArtifact = marks.includes(true);
      if (op === OP.beginMarkedContent || op === OP.beginMarkedContentProps) {
        const args = argsArray[index] as unknown[] | null | undefined;
        marks.push(op === OP.beginMarkedContentProps && args?.[0] === "Artifact");
        continue;
      }
      if (op === OP.endMarkedContent) {
        marks.pop();
        continue;
      }
      if (inArtifact) {
        if (!STATE_ONLY.has(op)) paintsInArtifact = true;
      } else if (!STATE_ONLY.has(op)) {
        ours = false;
      }
    }
    if (depth === 0 && ours && paintsInArtifact && marks.length === 0) {
      ranges.push({ begin, end: index });
    }
    index += 1;
  }
  return ranges;
}

/**
 * The render filter that leaves the MRNote decoration forms out, or null when
 * the page draws none (render it as it is).
 */
export function pdfWithoutManagedDecorationsFilter(
  fnArray: ArrayLike<number>,
  argsArray: ArrayLike<unknown>,
): ((index: number) => boolean) | null {
  const ranges = pdfManagedDecorationFormRanges(fnArray, argsArray);
  if (ranges.length === 0) return null;
  // (A font is waited for where the page first uses it, in the form or not.)
  return (index) => fnArray[index] === OP.dependency ||
    !ranges.some((range) => index >= range.begin && index <= range.end);
}
