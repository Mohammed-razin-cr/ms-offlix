/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createContext, type CSSProperties } from "react";

import { presentationKernedFontFamily } from "@mrnote/core/web/lib/presentation-font-face-reads.ts";
import { designPxToPoints } from "@mrnote/core/web/lib/presentation/text-units.ts";























export function presentationTextShapingCss(
  kerningFrom: unknown,
  runSizesPt: readonly (number | undefined)[] | null,
  autofitScale = 1,
): CSSProperties {
  return {
    fontVariantLigatures: "no-common-ligatures",
    ...(presentationBodyUnkerned(kerningFrom, runSizesPt, autofitScale) ? { fontKerning: "none" as const } : {}),
  };
}

/**
 * The size, in points, from which PowerPoint kerns a box's runs where neither the box nor an inherited style states
 * one: `p:defaultTextStyle`'s `a:defRPr@kern="1200"`, at all nine levels, in PowerPoint's new deck and in the
 * template MRAI's download starts from (python-pptx's default.pptx); every Office theme's master states the same for
 * its title, body and other text (GAP K9m).
 */
export const POWERPOINT_DEFAULT_KERNING_PT = 12;

/** Whether PowerPoint kerns none of a body's pairs (see `presentationTextShapingCss`). `kerningFrom` undefined: the
 * box states no threshold, and the default text style's 12 pt holds (`POWERPOINT_DEFAULT_KERNING_PT`). */
export function presentationBodyUnkerned(
  kerningFrom: unknown,
  runSizesPt: readonly (number | undefined)[] | null,
  autofitScale = 1,
): boolean {
  if (kerningFrom === undefined) kerningFrom = POWERPOINT_DEFAULT_KERNING_PT;
  if (kerningFrom === 0) return true;
  if (typeof kerningFrom !== "number" || !Number.isFinite(kerningFrom) || kerningFrom < 0) return false;
  if (!runSizesPt) return false;
  const scale = Number.isFinite(autofitScale) && autofitScale > 0 ? autofitScale : 1;
  return runSizesPt.every((size) => typeof size === "number" && size * scale < kerningFrom);
}

/**
 * How the runs of a body the browser draws are kerned (GAP K9m): PowerPoint kerns a run's pairs when its drawn
 * size (after autofit) reaches the body's kern size, and draws every other run unkerned. `thresholdPt` is the
 * body's (`source.nativeKerning`, else what its placeholder inherits, else `POWERPOINT_DEFAULT_KERNING_PT`); 0
 * kerns nothing. `bodyFontFamily` and `bodySizePx` are the served stack and CSS size a run that states neither
 * inherits. Absent (a host that does not say), runs keep the body's drawing.
 */
export interface PresentationRunKerning {
  readonly thresholdPt: number;
  readonly bodyFontFamily?: string;
  readonly bodySizePx?: number;
}

export const PresentationRunKerningContext = createContext<PresentationRunKerning | null>(null);

/** Whether a run drawn at `sizePx` (CSS px of the slide's design, autofit applied) is kerned under `thresholdPt`. */
export function presentationRunKerned(thresholdPt: number, sizePx: number | undefined): boolean {
  if (!(thresholdPt > 0)) return false;
  // A run whose size is not known reaches the threshold (as `presentationBodyUnkerned` reads it).
  if (typeof sizePx !== "number" || !Number.isFinite(sizePx)) return true;
  return designPxToPoints(sizePx) >= thresholdPt - 1e-6;
}

/**
 * A run's CSS as PowerPoint kerns it: kerned, its face's kerned twin ahead of its stack
 * (`presentationKernedFontFamily`: a metric clone has no pairs of its own) and `font-kerning: normal`; else its
 * plain stack, stated (the body may draw the twin) and `font-kerning: none`. The twin is never named for a run
 * that is not kerned, so its file loads only for text PowerPoint kerns.
 */
export function presentationRunKerningCss(css: CSSProperties, kerning: PresentationRunKerning | null): CSSProperties {
  if (!kerning) return css;
  const family = typeof css.fontFamily === "string" && css.fontFamily ? css.fontFamily : kerning.bodyFontFamily;
  const size = typeof css.fontSize === "number" ? css.fontSize : kerning.bodySizePx;
  if (presentationRunKerned(kerning.thresholdPt, size)) {
    return { ...css, ...(family ? { fontFamily: presentationKernedFontFamily(family) } : {}), fontKerning: "normal" };
  }
  return { ...css, ...(family ? { fontFamily: family } : {}), fontKerning: "none" };
}

/**
 * A body's own CSS (what its text that is in no run draws by: an unformatted body, a field being typed in) as
 * PowerPoint kerns it: the kerned twin and `font-kerning: normal` unless every run is below the threshold
 * (`presentationBodyUnkerned`), else the plain stack and `font-kerning: none`.
 */
export function presentationBodyKerningCss(
  css: CSSProperties,
  kerningFrom: unknown,
  runSizesPt: readonly (number | undefined)[] | null,
  autofitScale = 1,
): CSSProperties {
  if (presentationBodyUnkerned(kerningFrom, runSizesPt, autofitScale)) return { ...css, fontKerning: "none" };
  const family = typeof css.fontFamily === "string" && css.fontFamily ? presentationKernedFontFamily(css.fontFamily) : css.fontFamily;
  return { ...css, ...(family ? { fontFamily: family } : {}), fontKerning: "normal" };
}
