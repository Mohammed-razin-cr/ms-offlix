/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Bold text in an Office family that ships no bold face.
//
// Office draws such a family's bold by emboldening its regular (宋体/SimSun,
// 黑体, MS Gothic, Batang, ...: Excel for Mac's bold 宋体 heading is a heavy
// SimSun, r9/P18_48539). The alias stylesheet declares no bold face for them
// (scripts/sync-office-fonts.mjs, officeHasBold), leaving the bold to the
// browser's synthesis -- which WebKit and Firefox draw, but Chrome on macOS

// font): the bold text drew regular. The family list below is that
// rule over local-names.json (a test keeps the two equal); a browser found
// not to synthesize gets a text stroke in its place, set once on the root as
// --office-faux-bold-stroke (0 until measured, and everywhere synthesis works).

import { stackPrimaryFamily } from "./hangul-em";
import { NO_BOLD_FAMILIES } from "./no-bold-families";

/** The families the list holds (for the test that derives it again). */
export const OFFICE_NO_BOLD_FAMILIES: readonly string[] = [...NO_BOLD_FAMILIES];

/** The stroke width a faux-bold run carries: the root's measured value, else none. */
export const OFFICE_FAUX_BOLD_STROKE_WIDTH = "var(--office-faux-bold-stroke, 0px)";

/** About one pixel at 11pt, as Office's emboldening thickens the regular strokes. */
const FAUX_BOLD_STROKE = "0.06em";

/**
 * PowerPoint's simulated bold, as its own PDFs print it: the glyphs filled and
 * stroked in their fill (`2 Tr`) with a line one thirty-fifth of the em wide.
 * Measured, not estimated: the `w` of every 2 Tr text object over its em in
 * PowerPoint 365's Export to PDF of tpl-v3-look3 kickoff-en
 * (office-truth/probes/tpl-v3-look3-fetched/out/kickoff-en.pdf) -- 41 of 41
 * bold Franklin Gothic Demi runs at 0.0286 em, at six sizes from 12 to
 * 22.6 pt (1/35 = 0.02857). The slide draws it so in every browser, the
 * browser's own bold synthesis off on those runs alone
 * (PresentationEngineTextBody engineFauxBoldPaint), as the deck's PDF export
 * does (presentation_pdf.FAUX_BOLD_STROKE_EM).
 */
export const POWERPOINT_FAUX_BOLD_STROKE_EM = 1 / 35;
export const POWERPOINT_FAUX_BOLD_STROKE_WIDTH = `${Number(POWERPOINT_FAUX_BOLD_STROKE_EM.toFixed(5))}em`;

/** The first family of a CSS font-family list, unquoted. */
function primaryFamily(fontFamily: string): string {
  // A Hangul clone in front of the family (hangul-em.ts) is not the family asked for.
  return stackPrimaryFamily(fontFamily);
}

/**
 * Whether bold text set in `fontFamily` (a CSS family list; its first family
 * is the one asked for) is an Office family with no bold face, emboldened
 * from its regular.
 */
export function officeFamilyHasNoBold(fontFamily: string | null | undefined): boolean {
  if (typeof fontFamily !== "string" || !fontFamily) return false;
  return NO_BOLD_FAMILIES.has(primaryFamily(fontFamily).toLowerCase());
}

let probed = false;

/**
 * Measure once whether this browser synthesizes bold for a face that has
 * none, and when it does not, give faux-bold runs their stroke. A web font
 * declared at 400 only is drawn at 400 and 700 on a canvas: the same ink
 * means no synthesis. Idempotent; does nothing outside a browser.
 */
export function ensureOfficeFauxBoldProbe(): void {
  if (probed || typeof document === "undefined" || typeof FontFace === "undefined") return;
  probed = true;
  const face = new FontFace("mrai-faux-bold-probe", "url(/fonts/office/archivo-black/400-latin.woff2) format(\"woff2\")", { weight: "400" });
  void face.load().then((loaded) => {
    document.fonts.add(loaded);
    try {
      if (!synthesizesBold()) document.documentElement.style.setProperty("--office-faux-bold-stroke", FAUX_BOLD_STROKE);
    } finally {
      document.fonts.delete(loaded);
    }
  }).catch(() => {});
}

function synthesizesBold(): boolean {
  const canvas = document.createElement("canvas");
  canvas.width = 160;
  canvas.height = 40;
  const context = canvas.getContext("2d", { willReadFrequently: true });
  if (!context) return true;
  const ink = (weight: number): number => {
    context.clearRect(0, 0, canvas.width, canvas.height);
    context.font = `${weight} 28px "mrai-faux-bold-probe"`;
    context.fillStyle = "#000";
    context.textBaseline = "top";
    context.fillText("HIIH", 4, 4);
    const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data;
    let sum = 0;
    for (let index = 3; index < pixels.length; index += 4) sum += pixels[index];
    return sum;
  };
  const regular = ink(400);
  // Unreadable canvas (fingerprinting protection): assume the browser draws it.
  return regular === 0 || ink(700) > regular * 1.05;
}
