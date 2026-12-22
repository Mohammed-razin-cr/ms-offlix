/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { PX_PER_PT } from "@mrnote/core/web/lib/office-units.ts";
import { normalizeTextRotation } from "@mrnote/core/web/lib/spreadsheet/cell-format.ts";

/** The cell's angle in degrees (+ rising, - falling) when its text is angled,
 * else null (level, quarter turn, stacked). */
export function spreadsheetAngledCellAngle(
  style: { textRotation?: unknown; verticalText?: unknown } | undefined,
): number | null {
  if (!style || style.verticalText === true) return null;
  const angle = normalizeTextRotation(style.textRotation);
  return angle === 0 || Math.abs(angle) === 90 ? null : angle;
}

export type AngledCellMode = "band" | "rect";

/** How an angled cell is drawn: a band when it carries a border of its own and
 * is not merged, else an upright rectangle; null for level text. */
export function spreadsheetAngledCellMode(
  style: { textRotation?: unknown; verticalText?: unknown } | undefined,
  options: { merged: boolean; ownBorder: boolean },
): AngledCellMode | null {
  if (spreadsheetAngledCellAngle(style) === null) return null;
  return options.ownBorder && !options.merged ? "band" : "rect";
}

/**
 * The horizontal alignment angled text is placed by. A stated one is kept;
 * General puts text that rises at the left and text that falls at the right
 * (measured: a General -45 cell starts where an explicit right one does).
 * `resolved` is what General gives the value level (numbers right).
 */
export function angledCellHorizontalAlign(
  stated: unknown,
  angle: number,
  resolved: "left" | "center" | "right",
): "left" | "center" | "right" {
  if (stated === "left" || stated === "center" || stated === "right") return stated;
  if (typeof stated === "string" && stated && stated !== "general") return resolved;
  return resolved === "left" && angle < 0 ? "right" : resolved;
}

export interface AngledCellBand {
  angle: number;
  /** Horizontal offset of the top edge against the bottom edge, px (+ right). */
  shift: number;
  /** The band's horizontal extent relative to the cell's left edge. */
  left: number;
  width: number;
  height: number;
  /** Corners, cell coordinates: bottom-left, bottom-right, top-right, top-left. */
  corners: readonly [readonly [number, number], readonly [number, number], readonly [number, number], readonly [number, number]];
}

export function spreadsheetAngledCellBand(angle: number, width: number, height: number): AngledCellBand {
  const shift = angledCellShift(angle, height);
  return {
    angle,
    shift,
    left: Math.min(0, shift),
    width: width + Math.abs(shift),
    height,
    corners: [[0, height], [width, height], [width + shift, 0], [shift, 0]],
  };
}

/** How far a band's top edge sits from its bottom edge, px (+ right). */
export function angledCellShift(angle: number, height: number): number {
  const theta = (Math.abs(angle) * Math.PI) / 180;
  return (angle > 0 ? 1 : -1) * (height / Math.tan(theta));
}

/** The band as a CSS clip-path for a box that starts at `band.left`. */
export function angledCellClipPath(band: AngledCellBand): string {
  return `polygon(${band.corners.map(([x, y]) => `${(x - band.left).toFixed(2)}px ${y.toFixed(2)}px`).join(", ")})`;
}

/**
 * The top border segments a band cell draws, in its own coordinates: its own
 * (between the top ends of its left and right edges) and, for a level
 * neighbour with a top border, the stretch that neighbour's top runs out to
 * over this cell. `rightShift` is the right-hand neighbour's shift when that
 * neighbour is a band too (its slant draws the shared edge), else null.
 */
export function angledCellTopSegments(
  band: AngledCellBand,
  width: number,
  rightShift: number | null,
): { own: readonly [number, number]; leftNeighbour: readonly [number, number] | null; rightNeighbour: readonly [number, number] | null } {
  const leftTop = band.shift;
  const rightTop = width + (rightShift ?? band.shift);
  return {
    own: [Math.min(leftTop, rightTop), Math.max(leftTop, rightTop)],
    // A level cell on the left reaches right to this cell's left edge top.
    leftNeighbour: leftTop > 0 ? [0, leftTop] : null,
    // A level cell on the right reaches left to this cell's right edge top
    // (this cell's own slant draws that edge when the neighbour is level).
    rightNeighbour: rightShift === null && rightTop < width ? [rightTop, width] : null,
  };
}

/** px per point at the grid's 96 dpi. */
const PT = PX_PER_PT;
// Line box of the turned text, as a share of the font size (Excel's GDI
// cell metrics, fitted: Calibri 11 ascent 10pt, descent 3pt).
const ASCENT = 10 / 11;
const DESCENT = 3 / 11;
// Windows Excel's printed placement, fitted to 600 angled cells (angles 15-75
// either way, 11 and 20 pt, every alignment, with and without borders; rms
// 0.3pt). In points, `sz` the font size; θ the angle. The baseline's lowest
// point (rising: its start, falling: its end) sits `a + b·sz + c·sz·cosθ`
// above the cell's bottom: unlike Excel for Mac, nothing is kept for the
// descent. Top-aligned, the turned box's top (the baseline's top end plus
// 0.966·sz·cosθ) sits `1.44 + 0.178·sz` below the cell's top; middle is the
// mean of the two.
const WIN_BOTTOM = { rising: [-0.373, 0.195, -0.1145], falling: [-0.604, 0.205, -0.1185] } as const;
const WIN_TOP = { pad: [1.437, 0.178], ascent: 0.966 } as const;
// Upright cell: the turned text reaches past its baseline start by
// `reach·sz·sinθ` (rising: its ascent to the left, falling: to the right),
// and that box keeps `a + b·sz` from the cell's sides.
const WIN_RECT = {
  rising: { reachLeft: 1.064, reachRight: 0.174, left: [0.824, 0.1195], right: [0.2085, 0.1212] },
  falling: { reachLeft: 0.057, reachRight: 1.197, left: [1.206, 0.1087], right: [0.082, 0.1093] },
} as const;
// Band: the baseline start keeps a distance from each slanted edge, measured
// across: on the ascent's side `a + b·sz`, whatever the angle; on the
// descent's side `a + b·sz + (c + d·sz)·sinθ`.
const WIN_BAND = {
  rising: { left: [1.503, 1.107, 0, 0], right: [-0.534, 0.0555, 0.95, 0.255] },
  falling: { left: [-0.577, 0.0784, 1.198, 0.1936], right: [1.4, 1.117, 0, 0] },
} as const;

export interface AngledTextInput {
  mode: AngledCellMode;
  angle: number;
  /** The cell's (spanned) width and height, px. */
  width: number;
  height: number;
  /** Text advance and font size, px. */
  textWidth: number;
  fontSize: number;
  align: "left" | "center" | "right";
  verticalAlign: "top" | "middle" | "bottom";
}

export interface AngledTextBox {
  /** Top-left corner of the line box before turning (cell coordinates, px):
   * draw it with transform-origin 0 0 and `rotate(rotate deg)`. */
  x: number;
  y: number;
  /** The line box's height (ascent + descent) and where its baseline sits. */
  lineHeight: number;
  ascent: number;
  rotate: number;
}

/** Where Excel draws an angled cell's text (see the file comment). */
export function angledCellTextBox(input: AngledTextInput): AngledTextBox {
  const { mode, angle, width: w, height: h, textWidth, fontSize, align, verticalAlign } = input;
  const theta = (Math.abs(angle) * Math.PI) / 180;
  const sin = Math.sin(theta);
  const cos = Math.cos(theta);
  const rising = angle > 0;
  const ascent = fontSize * ASCENT;
  const lineHeight = fontSize * (ASCENT + DESCENT);
  // Placement in points, x from the cell's left, y up from its bottom.
  const sz = fontSize / PT;
  const W = w / PT;
  const H = h / PT;
  const [b0, b1, b2] = rising ? WIN_BOTTOM.rising : WIN_BOTTOM.falling;
  const lowBottom = b0 + b1 * sz + b2 * sz * cos;
  const roof = H - (WIN_TOP.pad[0] + WIN_TOP.pad[1] * sz) - WIN_TOP.ascent * sz * cos;
  // Text longer than the row height is placed as if cut to what fits.
  const rise = Math.min((textWidth / PT) * sin, Math.max(0, roof - lowBottom));
  const length = sin > 0 ? rise / sin : 0;
  const lowTop = roof - rise;
  const low = verticalAlign === "top" ? lowTop : verticalAlign === "middle" ? (lowBottom + lowTop) / 2 : lowBottom;
  // The baseline's start: rising, its lowest point; falling, its highest.
  const startY = rising ? low : low + rise;
  let startX: number;
  if (mode === "rect") {
    const fit = rising ? WIN_RECT.rising : WIN_RECT.falling;
    const leftX = fit.left[0] + fit.left[1] * sz + fit.reachLeft * sz * sin;
    const rightX = W - (fit.right[0] + fit.right[1] * sz) - length * cos - fit.reachRight * sz * sin;
    startX = align === "right" ? rightX : align === "center" ? (leftX + rightX) / 2 : leftX;
  } else {
    // The slanted edges at the start's height: left at startY·cot (signed:
    // falling bands lean left), right a cell's width on.
    const cot = (rising ? 1 : -1) * (cos / sin);
    const fit = rising ? WIN_BAND.rising : WIN_BAND.falling;
    const across = (c: readonly [number, number, number, number]) => c[0] + c[1] * sz + (c[2] + c[3] * sz) * sin;
    const leftX = startY * cot + across(fit.left) / sin;
    const rightX = W + startY * cot - across(fit.right) / sin;
    startX = align === "right" ? rightX : align === "center" ? (leftX + rightX) / 2 : leftX;
  }
  // Back to the line box's top-left corner (px, y down): the baseline start
  // less the ascent along the turned text's down (rising (sin, cos),
  // falling (-sin, cos)).
  const x = startX * PT - ascent * (rising ? sin : -sin);
  const y = (H - startY) * PT - ascent * cos;
  return { x, y, lineHeight, ascent, rotate: rising ? -Math.abs(angle) : Math.abs(angle) };
}

export interface CssBorderLine {
  width: number;
  color: string;
  dash?: string;
  double?: boolean;
}

/** A CSS border declaration ("1px solid #000") as a stroke, or null for none. */
export function cssBorderLine(value: unknown): CssBorderLine | null {
  if (typeof value !== "string" || !value.trim()) return null;
  const width = Number.parseFloat(/(-?\d*\.?\d+)px/.exec(value)?.[1] ?? "1");
  const style = /\b(none|hidden|solid|dashed|dotted|double|groove|ridge|inset|outset)\b/.exec(value)?.[1] ?? "solid";
  if (style === "none" || style === "hidden" || !(width > 0)) return null;
  const color = value.replace(/(-?\d*\.?\d+)px/, "").replace(style, "").trim() || "currentColor";
  return {
    width,
    color,
    ...(style === "dashed" ? { dash: `${3 * width} ${width}` } : style === "dotted" ? { dash: `${width} ${width}` } : {}),
    ...(style === "double" ? { double: true } : {}),
  };
}

export interface AngledCellEdges {
  top?: string;
  right?: string;
  bottom?: string;
  left?: string;
  fill?: string;
  /** Level neighbours' top borders, run out over this cell to the top ends
   * of its slanted edges. */
  leftNeighbourTop?: string;
  rightNeighbourTop?: string;
  /** The right-hand neighbour's angle when it is a band (its slant draws the
   * shared edge), else null. */
  rightNeighbourAngle: number | null;
}

type Edge = readonly [string, string | undefined, number, number, number, number];

/** One stroke of a band cell's edges, in the cell's own coordinates (the band's box starts at `band.left`). */
export interface AngledBandStroke {
  side: string;
  x1: number; y1: number; x2: number; y2: number;
  color: string;
  width: number;
  dash?: string;
}

/**
 * The strokes a band cell draws (SpreadsheetAngledBand, and the grid's
 * canvas for a cell at rest): its slanted sides, its bottom, its own stretch
 * of top and its level neighbours' tops run out over it.
 */
export function angledBandStrokes(band: AngledCellBand, width: number, edges: AngledCellEdges, scale = 1): AngledBandStroke[] {
  const top = angledCellTopSegments(
    band,
    width,
    edges.rightNeighbourAngle !== null ? angledCellShift(edges.rightNeighbourAngle, band.height) : null,
  );
  const [bl, br, tr, tl] = band.corners;
  const lines: Edge[] = [
    ["bottom", edges.bottom, bl[0], bl[1], br[0], br[1]],
    ["right", edges.right, br[0], br[1], tr[0], tr[1]],
    ["left", edges.left, bl[0], bl[1], tl[0], tl[1]],
    ["top", edges.top, top.own[0], 0, top.own[1], 0],
    ...(top.leftNeighbour ? [["top-left", edges.leftNeighbourTop, top.leftNeighbour[0], 0, top.leftNeighbour[1], 0] as Edge] : []),
    ...(top.rightNeighbour ? [["top-right", edges.rightNeighbourTop, top.rightNeighbour[0], 0, top.rightNeighbour[1], 0] as Edge] : []),
  ];
  const strokes: AngledBandStroke[] = [];
  for (const [side, css, x1, y1, x2, y2] of lines) {
    const line = cssBorderLine(css);
    if (!line || (x1 === x2 && y1 === y2)) continue;
    const strokeWidth = (line.double ? line.width / 3 : line.width) * scale;
    // Level edges sit inside the row as the collapsed box's half-borders do.
    const inset = side === "bottom" ? -strokeWidth / 2 : side.startsWith("top") ? strokeWidth / 2 : 0;
    strokes.push({ side, x1, y1: y1 + inset, x2, y2: y2 + inset, color: line.color, width: strokeWidth, ...(line.dash ? { dash: line.dash } : {}) });
  }
  return strokes;
}
