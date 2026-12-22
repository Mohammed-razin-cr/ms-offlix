/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Spreadsheet image export (PNG) — "输出为图片" — WPS / Excel parity.
 *
 * Two targets:
 *   1. **Chart → PNG**: accepts the chart's `<svg>` element; serializes +
 *      rasters via the shared `lib/export/svg-to-png` pipeline.
 *   2. **Range / sheet → PNG**: renders a rectangular cell region (the user's
 *      selection or the whole used range) to a canvas: gridlines, cell
 *      backgrounds, and text drawn from the cell-model data.
 *
 * Architecture (unit-testability):
 *   - `computeRangeLayout` — PURE: geometry + style data for every cell in the
 *     range; no canvas, no DOM.  Fully unit-tested.
 *   - `drawRangeToCanvas` — thin browser-only wrapper that calls
 *     `computeRangeLayout` then issues canvas 2D API calls.
 *   - `exportChartSvgToPng` — delegates to `exportSvgElementToPng`.
 *   - `exportRangeToPng` — orchestrates the canvas path + download.
 *
 * The layout draws what the caller resolved: the sheet hands it each cell as
 * the grid paints it (its table style, conditional format, automatic General
 * alignment and font), its merges, hidden lines and the drawings over the
 * range, so the picture is the range as shown on screen, as Excel's Copy as
 * Picture is. It stays one file and is unit-tested without a browser.
 */

import {
  DEFAULT_SPREADSHEET_COLUMN_WIDTH_PX,
  DEFAULT_SPREADSHEET_ROW_HEIGHT_PX,
  resolvedColumnWidth,
  resolvedRowHeight,
  type SizeMap,
} from "@mrnote/core/web/lib/spreadsheet/grid-sizing.ts";
import { MAX_IMAGE_SRC_LENGTH } from "@mrnote/core/web/lib/spreadsheet/sheet-image.ts";
import { pictureObjectDisplaySrc } from "@mrnote/core/web/lib/page-picture-objects.ts";
import {
  cellIndentEdge,
  distributedLineUnits,
  effectiveVerticalAlign,
  indentPaddingPx,
  INDENT_STEP_PX,
  normalizeTextRotation,
  resolveBorderCss,
  rotatedTextVerticalAnchor,
  shrinkToFitFontScale,
  SPREADSHEET_WRAP_LINE_HEIGHT,
  type CellBorderStyle,
} from "@mrnote/core/web/lib/spreadsheet/cell-format.ts";
import {
  angledBandStrokes,
  angledCellHorizontalAlign,
  angledCellTextBox,
  spreadsheetAngledCellBand,
  type AngledBandStroke,
  type AngledCellBand,
  type AngledCellEdges,
} from "./angled-cell";
import {
  conditionalIconTextAllowancePx,
  DATA_BAR_BOX,
  dataBarFadedColor,
  type ConditionalDataBar,
} from "@mrnote/core/web/lib/spreadsheet/conditional-format.ts";
import {
  sparklineMarkerDiagonalPx,
  sparklinePoints,
  sparklineStrokeWidthPx,
  type Sparkline,
} from "@mrnote/core/web/lib/spreadsheet/sparkline.ts";
import { normalizeCellRuns } from "@mrnote/core/web/lib/spreadsheet/cell-rich-text.ts";
import type { NumberFormatLayoutPart } from "@mrnote/core/web/lib/spreadsheet/number-format.ts";
import { nativeFontSizeCss } from "@mrnote/core/web/lib/spreadsheet/native-font-size.ts";
import {
  cellPhoneticGuideLayout,
  phoneticRubyFontPx,
  type PhoneticGuideLayout,
} from "@mrnote/core/web/lib/spreadsheet/cell-phonetic.ts";
import {
  SPREADSHEET_SCRIPT_FONT_SCALE,
  cellAccountingUnderline,
  cellHorizontalFill,
  cellResolvedTextDirection,
  cellTextDirection,
  cellUnderlineKind,
  cellVerticalScript,
  horizontalFillText,
  scriptBaselineShiftPx,
  type SpreadsheetUnderlineKind,
} from "@mrnote/core/web/lib/spreadsheet/cell-text-effects.ts";
import { cssFontFamilyList } from "@mrnote/core/web/lib/css-font-family.ts";
import { spreadsheetFileFaceName } from "@mrnote/core/web/lib/spreadsheet/file-face-name.ts";
import { splitBehind } from "@mrnote/core/web/lib/regexp-behind.ts";

// Pieces that each end after white space: `split(/(?<=\s)/)` without the
// lookbehind, which Safari before 16.4 cannot compile.
const AFTER_SPACE = { char: /\s/ } as const;

// ---------------------------------------------------------------------------
// Inlined PNG-download utilities (mirrors lib/export/svg-to-png helpers;
// inlined here so this module has zero dependency on lib/export/svg-to-png and
// can be unit-tested in isolation — the test suite cannot follow imports that
// do not exist on the running checkout's disk at test time).
// ---------------------------------------------------------------------------

/** Derive a safe PNG filename from a label, same rules as svg-to-png. */
function _toPngFilename(label: string | undefined, fallback = "image"): string {
  const cleaned = (label ?? "")
    .replace(/\.png$/i, "")
    .replace(/[\\/:*?"<>| -]/g, " ")
    .replace(/\s+/g, "-")
    .replace(/^-+|-+$/g, "")
    .slice(0, 120);
  const stem = cleaned.length > 0 ? cleaned : fallback;
  return `${stem}.png`;
}

/** Trigger a browser download of a PNG Blob via a transient <a download>. */
function _downloadPngBlob(filename: string, blob: Blob): boolean {
  if (
    typeof document === "undefined" ||
    typeof URL === "undefined" ||
    typeof URL.createObjectURL !== "function"
  ) {
    return false;
  }
  const url = URL.createObjectURL(blob);
  const anchor = document.createElement("a");
  anchor.href = url;
  anchor.download = filename;
  anchor.rel = "noopener";
  document.body.appendChild(anchor);
  anchor.click();
  document.body.removeChild(anchor);
  URL.revokeObjectURL(url);
  return true;
}

// Options type for SVG export — mirrors SvgToPngOptions in svg-to-png.ts.
export interface SvgToPngOptions {
  width?: number;
  height?: number;
  scale?: number;
  background?: string | null;
}

// ---------------------------------------------------------------------------
// Types
// ---------------------------------------------------------------------------

/** One piece of in-cell rich text as the picture draws it; an absent field is
 *  the cell's own. */
export interface ExportTextRun {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  color?: string;
  /** Px, as the cell's own fontSize. */
  fontSize?: number;
  fontFamily?: string;
  /** The 2 of H2O: raised or lowered off the line, smaller (B399). */
  superscript?: boolean;
  subscript?: boolean;
}

/** Minimal cell model — mirrors the SpreadsheetCell subset we need. */
export interface ExportCell {
  /** Display text (already resolved: formula result / formatted value). */
  text: string;
  /** The cell's rich text when the grid draws it (B338): the runs concatenate
   *  to `text`. */
  runs?: ExportTextRun[];
  style?: {
    bold?: boolean;
    italic?: boolean;
    color?: string;
    backgroundColor?: string;
    textAlign?: "left" | "center" | "right";
    /** Top / Middle / Bottom; Bottom, Excel's default, when absent. */
    verticalAlign?: "top" | "middle" | "bottom";
    /** The cell's own face and size — an exported picture must draw the cells
     *  in their fonts, as Excel/WPS do, not in one hardcoded UI font. */
    fontFamily?: string;
    fontSize?: number;
    /** The CSS font-family list the grid paints the cell in (its face, else
     *  the theme or workbook default, then the app's fallbacks). Drawn in
     *  place of `fontFamily`, so the picture and the screen pick one face. */
    fontStack?: string;
    /** The edges a table style lays under the cell's own borders (the
     *  header's and the total row's rules): a cell's own edge wins. */
    tableBorderEdges?: CellBorderStyle["borderEdges"];
    /** Wrapped text breaks at the cell's width in the picture as on the grid. */
    wrapText?: boolean;
    /** Shrink to fit: the text is made to fit its cell, never run over its
     *  neighbours. */
    shrinkToFit?: boolean;
    /** The cell's borders, legacy box flags and rich edges alike, drawn in the
     *  picture over the gridlines (live audit B297). */
    border?: boolean;
    borderTop?: boolean;
    borderRight?: boolean;
    borderBottom?: boolean;
    borderLeft?: boolean;
    borderEdges?: CellBorderStyle["borderEdges"];
    /** The cell's own text effects, drawn as the grid draws them (live audit
     *  B397-B400, lib/spreadsheet/cell-text-effects): its underline kind, a
     *  whole-cell script, Fill alignment and its reading order. */
    underline?: boolean;
    underlineStyle?: "double" | "singleAccounting" | "doubleAccounting";
    superscript?: boolean;
    subscript?: boolean;
    horizontalFill?: boolean;
    centerAcross?: boolean;
    readingOrder?: "ltr" | "rtl";
    /** Format Cells > Alignment Justify / Distributed (XA, drawn in the
     *  picture since XD2): horizontal, vertical, and Justify distributed. */
    horizontalJustify?: "justify" | "distributed";
    verticalJustify?: "justify" | "distributed";
    justifyLastLine?: boolean;
    indent?: number;
    /** Format Cells > Alignment > Orientation: degrees, -90..90 (+ rising),
     *  and Vertical Text (stacked letters, Excel's textRotation 255). */
    textRotation?: number;
    verticalText?: boolean;
    /** The cell states no horizontal alignment of its own (General): turned
     *  text then places itself as Excel places it, and an indent counts from
     *  the left, whatever side `textAlign` (General's resolved side) says. */
    generalAlign?: boolean;
    /** Shrink to Fit's fitted size, px, as the grid fitted it; measured at
     *  draw time when absent. */
    shrunkFontSize?: number;
  };
  /** A number (its value is one): it never runs over its neighbours, it fits
   *  its column or shows #, as Excel draws it. */
  numeric?: boolean;
  /** A conditional format's data bar, under the text (Show Bar Only hides
   *  the value: `showValue` false). */
  dataBar?: ConditionalDataBar;
  /** A conditional format's icon-set icon at the cell's left, the value
   *  past it (Show Icon Only hides the value). */
  icon?: ExportCellIcon;
  /** The cell's sparkline, its background, under its text. */
  sparkline?: ExportSparkline;
  /** A Table's or AutoFilter's drop-down button on a header cell, as the
   *  window shows it. */
  filterButton?: ExportFilterButton;
  /** The picture the cell shows as its value (Place in Cell, or a formula
   *  returning one), drawn in place of its `#VALUE!` fallback text. */
  picture?: ExportCellPicture;
  /** Insert > Checkbox: the box the grid draws in place of the cell's
   *  TRUE/FALSE, checked or not (user audit S-117). */
  checkbox?: { checked: boolean };
  /** The phonetic guide the cell shows (Show Phonetic Field), the grid's own
   *  layout of it (live audit B388). */
  phonetic?: PhoneticGuideLayout;
  /** A number format that fills (`* ` in the accounting formats): what comes
   *  before the fill sits at the cell's left edge, what follows it at the
   *  right, as the grid lays it out (live audit S-035). */
  numberLayout?: readonly NumberFormatLayoutPart[];
}

/** An icon-set icon: its glyph, and the glyph's image when it is drawn
 *  (the grid's own, ConditionalIconGlyph rendered once; absent while it is
 *  still being made, when the icon is left out and the layout's fingerprint
 *  says so). */
export interface ExportCellIcon {
  iconSet: string;
  index: number;
  count: number;
  iconOnly?: boolean;
  image?: CanvasImageSource;
}

/** A sparkline as the cell draws it: its settings (colours resolved against
 *  the theme) and the values it plots. */
export interface ExportSparkline {
  sparkline: Sparkline;
  values: ReadonlyArray<number | null>;
  axisBounds?: { minimum?: number; maximum?: number };
}

/** A header's filter button: the plain arrow, the funnel of a filtered
 *  column, or the sort a column is sorted by. */
export interface ExportFilterButton {
  state: "arrow" | "filtered" | "ascending" | "descending";
  /** Drawn in the filtered colours (a Table column sorted by keeps its
   *  triangle); a funnel or a sort's arrow always is. */
  active?: boolean;
}

/** An in-cell picture as the export draws it: fitted in the cell keeping its
 *  aspect ratio, placed along `position` (CSS object-position keywords, from
 *  {@link cellPictureObjectPosition}), exactly as the grid draws it. */
export interface ExportCellPicture {
  src: string;
  position?: string;
}

/** One drawn border edge: a solid or doubled band of `width` px in `color`. */
export interface BorderEdgeLine {
  width: number;
  color: string;
  double: boolean;
}

/** Resolved geometry + paint data for a single cell in the export layout. */
export interface CellLayout {
  /** Pixel offset from the left edge of the canvas (after the row-header). */
  x: number;
  /** Pixel offset from the top edge of the canvas (after the col-header). */
  y: number;
  width: number;
  height: number;
  text: string;
  bold: boolean;
  italic: boolean;
  /** Resolved px size for this cell's text (EXPORT_FONT_SIZE_PX when unset). */
  fontSize: number;
  /** Resolved family stack, already quoted/sanitized; the default when unset. */
  fontFamily: string;
  textColor: string;
  /** `null` = transparent (use canvas background). */
  backgroundColor: string | null;
  textAlign: "left" | "center" | "right";
  /** Where the text block stands in the cell's height (Bottom by default). */
  verticalAlign: "top" | "middle" | "bottom";
  /** The text's hard lines (a CHAR(10) break is one line per part); a wrapped
   *  cell breaks each further at draw time (live audit B280). */
  lines: string[];
  /** Rich text, each run's look resolved against the cell's (B338). */
  runs?: LayoutTextRun[];
  wrapText: boolean;
  borders: {
    top?: BorderEdgeLine;
    right?: BorderEdgeLine;
    bottom?: BorderEdgeLine;
    left?: BorderEdgeLine;
  };
  /** The cell's picture value, drawn fitted in the cell instead of text. */
  picture?: ExportCellPicture;
  /** A check box, drawn centred in the cell instead of its TRUE/FALSE. */
  checkbox?: { checked: boolean };
  /** The shown phonetic guide, drawn in the band over the text, which then
   *  sits in the rest of the cell. */
  phonetic?: LayoutPhoneticGuide;
  /** The cell's underline: under the characters, or for the accounting kinds
   *  a rule across the whole cell under the last line. */
  underline?: SpreadsheetUnderlineKind;
  /** A whole-cell script: the text drawn smaller, raised or lowered. */
  script?: "superscript" | "subscript";
  /** Fill alignment: the text repeated as many whole times as fit. */
  fill?: true;
  /** A number format's fill: parts before it at the left, after it at the
   *  right, the fill character repeated between (ExportCell.numberLayout). */
  numberLayout?: readonly NumberFormatLayoutPart[];
  /** The base direction the text is laid out in, set when the cell has one
   *  of its own or its text is right to left. */
  direction?: "ltr" | "rtl";
  /** Horizontal Justify / Distributed: the text wraps and its lines are
   *  spread across the cell (Distributed: every line, with the indent on
   *  both sides; Justify: all but a paragraph's last unless
   *  `justifyLastLine`). */
  horizontalSpread?: "justify" | "distributed";
  justifyLastLine?: boolean;
  /** Indent in px, on both sides for Distributed. */
  spreadIndent?: number;
  /** Vertical Justify (lines from the top edge to the bottom one, a single
   *  line at the top) / Distributed (spread evenly, a single line centred). */
  verticalSpread?: "justify" | "distributed";
  /** Text that does not wrap runs over the empty cells beside it, as Excel
   *  draws it on the sheet, in print and in Copy as Picture: the widths (px,
   *  canvas left and right) of the unbroken empty cells next to it within the
   *  range. Set on a cell whose text may overflow; the text is drawn at its
   *  own width, never condensed, cut where these run out. */
  overflow?: { left: number; right: number };
  /** The text's own insets past the cell padding, px: the indent on the side
   *  it counts from and an icon-set icon's room at the left. */
  indentLeft?: number;
  indentRight?: number;
  /** A number: cut at the cell's edges, never run over nor condensed. */
  numeric?: true;
  /** Shrink to Fit: the text is drawn at the size that fits the cell
   *  (`shrunkFontSize` when the caller fitted it, else measured). */
  shrink?: true;
  shrunkFontSize?: number;
  /** Turned text: the angle, -90..90 (+ rising), and how it is placed. */
  rotation?: number;
  /** Vertical Text: the letters stacked upright, a column a line. */
  stacked?: true;
  /** Where turned or stacked text stands across the cell (General places it
   *  as Excel does) and down it. */
  orientedAlign?: "left" | "center" | "right";
  orientedVerticalAlign?: "top" | "middle" | "bottom";
  /** An angled cell with a border of its own: Excel's slanted band, its fill
   *  and edges in place of the cell's (lib/spreadsheet/angled-cell). */
  band?: { shape: AngledCellBand; strokes: AngledBandStroke[]; fill?: string };
  dataBar?: ConditionalDataBar;
  icon?: ExportCellIcon;
  sparkline?: ExportSparkline;
  filterButton?: ExportFilterButton;
  /** The filter button stands at the cell's left (a right-to-left sheet). */
  filterButtonAtLeft?: true;
}

/** A cell's phonetic guide with its font resolved for the canvas. */
export interface LayoutPhoneticGuide {
  segments: PhoneticGuideLayout["segments"];
  alignment: PhoneticGuideLayout["alignment"];
  bandHeight: number;
  /** Canvas font shorthand of the readings. */
  font: string;
  color: string;
}

/** A run of a cell's rich text with every field resolved. */
export interface LayoutTextRun {
  text: string;
  bold: boolean;
  italic: boolean;
  underline: boolean;
  strike: boolean;
  fontSize: number;
  fontFamily: string;
  color: string;
  /** How far a raised (negative) or lowered run's baseline moves, px; its
   *  `fontSize` is already the script's smaller size. */
  baselineShift?: number;
}

/** A drawing over the range (a chart, picture or shape), as a picture of
 *  itself placed at its frame. */
export interface RangePictureDrawing {
  /** The drawing rendered as an image (a PNG data URL). */
  src: string;
  /** The frame, in CSS px from the range's top-left corner as the sheet runs
   *  left to right; it may stand partly outside the range, and the picture
   *  shows only the part over the range, as Excel's does. */
  left: number;
  top: number;
  width: number;
  height: number;
}

/** A drawing placed on the picture's canvas. */
export interface DrawingLayout {
  src: string;
  x: number;
  y: number;
  width: number;
  height: number;
}

/** Pure layout result for a range of cells. */
export interface RangeLayout {
  /** Total canvas width in CSS pixels. */
  canvasWidth: number;
  /** Total canvas height in CSS pixels. */
  canvasHeight: number;
  cells: CellLayout[];
  /** The cells' left/right text inset, px ({@link EXPORT_CELL_PADDING_X}
   *  when absent). */
  cellPaddingX?: number;
  /** The drawings over the range, bottom first, drawn over the cells. */
  drawings?: DrawingLayout[];
}

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------

/** Cell width (px) of a column with no override when the caller gives no sheet
 * default: a new sheet's grid default, so the picture matches the grid. */
export const EXPORT_DEFAULT_COL_WIDTH = DEFAULT_SPREADSHEET_COLUMN_WIDTH_PX;
/** Cell height (px) of a row with no override when the caller gives no sheet
 * default: a new sheet's grid default. */
export const EXPORT_DEFAULT_ROW_HEIGHT = DEFAULT_SPREADSHEET_ROW_HEIGHT_PX;
/** Grid-line colour used in the canvas export. */
export const EXPORT_GRID_LINE_COLOR = "#d0d0d0";
/** Default text colour when the cell carries none. */
export const EXPORT_DEFAULT_TEXT_COLOR = "#1a1a1a";
/** Font family used when drawing text on the export canvas. Canvas cannot
 *  resolve CSS var(), so the CJK coverage is spelled out. */
export const EXPORT_FONT_FAMILY =
  'system-ui, "PingFang SC", "Noto Sans SC", "Microsoft YaHei", sans-serif';

/** A cell's face, quoted and sanitized, backed by the default stack — the same
 *  two rules the grid renderer applies (quote + fallback), so the picture and
 *  the screen agree on what an imported face falls back to. */
export function exportFontStack(face: unknown): string {
  // The file's name whole, parentheses included, as the sheet's CSS names it
  // (spreadsheetFileFaceName): "Var(--ff-mono)" stays that face, not an
  // unknown "Var--ff-mono".
  const safe = typeof face === "string" ? spreadsheetFileFaceName(face.trim()) : "";
  return safe ? `"${safe}", ${EXPORT_FONT_FAMILY}` : EXPORT_FONT_FAMILY;
}

/** A CSS font-family list (the grid's) as the canvas can take it: each name
 *  kept as written, a token the canvas cannot resolve (a `var()`) or one that
 *  could break out of the font shorthand dropped; the default stack when
 *  nothing is left. */
export function exportCssFontStack(stack: unknown): string {
  if (typeof stack !== "string") return EXPORT_FONT_FAMILY;
  // Split at the commas between names, not those inside a quoted name.
  const names: string[] = [];
  let current = "";
  let quote: string | null = null;
  for (const ch of stack.slice(0, 2_000)) {
    if (quote) {
      if (ch === quote) quote = null;
    } else if (ch === '"' || ch === "'") {
      quote = ch;
    } else if (ch === ",") {
      names.push(current.trim());
      current = "";
      continue;
    }
    current += ch;
  }
  if (!quote) names.push(current.trim());
  const kept = names.filter((name) => name !== "" && !/[\\;{}()<>]/.test(name));
  return kept.length > 0 ? kept.join(", ") : EXPORT_FONT_FAMILY;
}
/** Base font size (px) for cell text. */
export const EXPORT_FONT_SIZE_PX = 12;
/** Horizontal text padding inside each cell. */
export const EXPORT_CELL_PADDING_X = 4;
/** Top / bottom inset of a vertically spread text block (XA). */
const EXPORT_CELL_PADDING_Y = 2;
/** Browser raster guardrails for a pasted range picture. The pixel-area cap
 * bounds the backing RGBA allocation (~64 MiB before PNG encoding), while the
 * edge cap stays within the common cross-browser canvas limit. */
export const MAX_RANGE_PICTURE_CANVAS_EDGE = 16_384;
export const MAX_RANGE_PICTURE_CANVAS_PIXELS = 16_777_216;

// ---------------------------------------------------------------------------
// Pure geometry + layout computation (unit-testable without a browser)
// ---------------------------------------------------------------------------

/** Input describing a rectangular cell region to export. */
export interface RangeLayoutInput {
  /** Inclusive row/column bounds. */
  r1: number;
  r2: number;
  c1: number;
  c2: number;
  /**
   * Flat map `"row:col" → ExportCell`.  Missing entries are treated as blank
   * cells (white background, empty text).
   */
  cells: Record<string, ExportCell | undefined>;
  /**
   * Per-column width overrides from the sheet model.  Absent columns use
   * `defaultColumnWidth`.
   */
  columnWidths?: SizeMap;
  /**
   * Per-row height overrides from the sheet model.  Absent rows use
   * `defaultRowHeight`.
   */
  rowHeights?: SizeMap;
  /** The sheet's own width of a column without an override (an imported or
   * customised default), {@link EXPORT_DEFAULT_COL_WIDTH} when absent. */
  defaultColumnWidth?: number;
  /** The sheet's own height of a row without an override,
   * {@link EXPORT_DEFAULT_ROW_HEIGHT} when absent. */
  defaultRowHeight?: number;
  /**
   * The sheet's merged ranges. A merge's anchor is drawn as one cell over the
   * part of the merge inside the range (a centred title across two columns is
   * centred across both, with no gridline between them), and the cells it
   * covers are not drawn at all.
   */
  merges?: ReadonlyArray<{ row: number; col: number; rowSpan: number; colSpan: number }>;
  /** Rows and columns the sheet hides (filters, outlines, manual hiding): they
   *  are not in the picture, as they are not on the grid (live audit B279). */
  hiddenRows?: ReadonlySet<number>;
  hiddenColumns?: ReadonlySet<number>;
  /** The sheet runs right to left (sheetView rightToLeft): the picture keeps
   *  the screen's column order, the range's first column on the right. The
   *  text itself is never mirrored. */
  rightToLeft?: boolean;
  /** The cells' left/right text inset in px: the grid's own, so text stands
   *  and wraps where it does on screen ({@link EXPORT_CELL_PADDING_X} when
   *  absent). */
  cellPaddingX?: number;
  /** The drawings over the sheet (charts, pictures, shapes), bottom first,
   *  each as a picture of itself at its frame: the ones over the range are
   *  drawn over its cells and cut at its edges, as Excel's Copy as Picture
   *  of a range shows the objects on it. */
  drawings?: ReadonlyArray<RangePictureDrawing>;
  /** One indent level, px: an imported grid's is its Normal font's three
   *  spaces ({@link INDENT_STEP_PX} when absent). */
  indentStepPx?: number;
}

/** A border edge as the CSS declaration the angled band reads. */
function borderEdgeCss(edge: BorderEdgeLine | undefined): string | undefined {
  return edge ? `${edge.width}px ${edge.double ? "double" : "solid"} ${edge.color}` : undefined;
}

/** The border edges of a cell as the picture draws them: its own, over the
 *  edges a table style lays under it. */
function exportBorders(style: ExportCell["style"]): CellLayout["borders"] {
  if (!style) return {};
  const parse = (value: string | undefined): BorderEdgeLine | undefined => {
    const m = value && /^(\d+(?:\.\d+)?)px\s+(\S+)\s+(.+)$/.exec(value);
    if (!m) return undefined;
    return { width: Number(m[1]), color: m[3], double: m[2] === "double" };
  };
  const edgesOf = (css: ReturnType<typeof resolveBorderCss>): CellLayout["borders"] => {
    const box = parse(css.border);
    return {
      top: parse(css.borderTop) ?? box,
      right: parse(css.borderRight) ?? box,
      bottom: parse(css.borderBottom) ?? box,
      left: parse(css.borderLeft) ?? box,
    };
  };
  const own = edgesOf(resolveBorderCss(style));
  const table = style.tableBorderEdges
    ? edgesOf(resolveBorderCss({ borderEdges: style.tableBorderEdges }))
    : {};
  const out: CellLayout["borders"] = {};
  const top = own.top ?? table.top;
  const right = own.right ?? table.right;
  const bottom = own.bottom ?? table.bottom;
  const left = own.left ?? table.left;
  if (top) out.top = top;
  if (right) out.right = right;
  if (bottom) out.bottom = bottom;
  if (left) out.left = left;
  return out;
}

/**
 * Compute the full pixel layout for a rectangular cell range without any
 * canvas / DOM interaction.
 *
 * The result is a flat list of `CellLayout` objects (one per cell in row-major
 * order) plus the total canvas size.
 */
export function computeRangeLayout(input: RangeLayoutInput): RangeLayout {
  const { r1, r2, c1, c2, cells, columnWidths, rowHeights } = input;
  const positive = (value: number | undefined, fallback: number) =>
    typeof value === "number" && Number.isFinite(value) && value > 0 ? value : fallback;
  const defaultColumnWidth = positive(input.defaultColumnWidth, EXPORT_DEFAULT_COL_WIDTH);
  const defaultRowHeight = positive(input.defaultRowHeight, EXPORT_DEFAULT_ROW_HEIGHT);

  // Cumulative column offsets within the export (relative to canvas x=0).
  const colWidthOf = (col: number) =>
    resolvedColumnWidth(col, columnWidths, defaultColumnWidth);
  const rowHeightOf = (row: number) =>
    resolvedRowHeight(row, rowHeights, defaultRowHeight);

  const rowVisible = (row: number) => !input.hiddenRows?.has(row);
  const colVisible = (col: number) => !input.hiddenColumns?.has(col);
  // A hidden line has no extent in the picture, exactly as on the grid.
  const visibleColWidth = (col: number) => (colVisible(col) ? colWidthOf(col) : 0);
  const visibleRowHeight = (row: number) => (rowVisible(row) ? rowHeightOf(row) : 0);

  // Build cumulative column x-offsets for [c1..c2].
  const colOffsets: number[] = [];
  let xCursor = 0;
  for (let c = c1; c <= c2; c++) {
    colOffsets.push(xCursor);
    xCursor += visibleColWidth(c);
  }
  const totalWidth = xCursor;

  // Build cumulative row y-offsets for [r1..r2].
  const rowOffsets: number[] = [];
  let yCursor = 0;
  for (let r = r1; r <= r2; r++) {
    rowOffsets.push(yCursor);
    yCursor += visibleRowHeight(r);
  }
  const totalHeight = yCursor;

  // Each merge clipped to the range: its first cell inside the range draws
  // the whole clipped span and the rest are covered.
  const spanAt = new Map<string, { rows: number; cols: number }>();
  const covered = new Set<string>();
  for (const merge of input.merges ?? []) {
    const mr1 = Math.max(r1, merge.row);
    const mc1 = Math.max(c1, merge.col);
    const mr2 = Math.min(r2, merge.row + merge.rowSpan - 1);
    const mc2 = Math.min(c2, merge.col + merge.colSpan - 1);
    if (mr1 > mr2 || mc1 > mc2 || (mr1 === mr2 && mc1 === mc2)) continue;
    spanAt.set(`${mr1}:${mc1}`, { rows: mr2 - mr1 + 1, cols: mc2 - mc1 + 1 });
    for (let r = mr1; r <= mr2; r++) {
      for (let c = mc1; c <= mc2; c++) {
        if (r !== mr1 || c !== mc1) covered.add(`${r}:${c}`);
      }
    }
  }
  // Excel's overflow: a cell's text that does not wrap runs over the empty
  // cells next to it (no value, no picture, not in a merge), left aligned to
  // the right, right aligned to the left, centred both ways; a hidden column
  // has no width and is passed over; the range's edge and the first cell with
  // something in it stop it.
  const emptyForOverflow = (row: number, col: number): boolean => {
    const key = `${row}:${col}`;
    if (covered.has(key) || spanAt.has(key)) return false;
    const neighbour = cells[key];
    return !neighbour || (!(neighbour.text ?? "") && !neighbour.picture?.src && !neighbour.checkbox);
  };
  const freeWidth = (row: number, col: number, step: 1 | -1): number => {
    let width = 0;
    for (let c = col + step; c >= c1 && c <= c2; c += step) {
      if (!emptyForOverflow(row, c)) break;
      width += visibleColWidth(c);
    }
    return width;
  };
  const padX =
    typeof input.cellPaddingX === "number" && Number.isFinite(input.cellPaddingX) && input.cellPaddingX >= 0
      ? input.cellPaddingX
      : EXPORT_CELL_PADDING_X;
  const indentStep = positive(input.indentStepPx, INDENT_STEP_PX);
  // Angled cells drawn as Excel's band (a border of their own, not merged):
  // their neighbours' edges are read once every cell is laid out.
  const bandCells: Array<{ layout: CellLayout; row: number; col: number; angle: number }> = [];
  const layoutAt = new Map<string, CellLayout>();
  const cellLayouts: CellLayout[] = [];
  for (let ri = 0; ri <= r2 - r1; ri++) {
    for (let ci = 0; ci <= c2 - c1; ci++) {
      const row = r1 + ri;
      const col = c1 + ci;
      const key = `${row}:${col}`;
      if (covered.has(key)) continue;
      if (!rowVisible(row) || !colVisible(col)) continue;
      const span = spanAt.get(key);
      let width = colWidthOf(col);
      let height = rowHeightOf(row);
      for (let extra = 1; span && extra < span.cols; extra++) width += visibleColWidth(col + extra);
      for (let extra = 1; span && extra < span.rows; extra++) height += visibleRowHeight(row + extra);
      const cell = cells[key];
      const style = cell?.style ?? {};
      // A picture value draws the picture, never its `#VALUE!` fallback.
      const picture = cell?.picture?.src ? cell.picture : undefined;
      const checkbox = cell?.checkbox ? { checked: cell.checkbox.checked === true } : undefined;
      // Show Bar Only and Show Icon Only hide the value (Microsoft Support,
      // "Use conditional formatting to highlight information").
      const valueHidden = cell?.dataBar?.showValue === false || cell?.icon?.iconOnly === true;
      const text = picture || checkbox || valueHidden ? "" : (cell?.text ?? "");
      // Orientation (Format Cells > Alignment): an angle, a quarter turn, or
      // Vertical Text's stacked letters; a Fill cell stays level.
      const stacked = Boolean(text) && style.verticalText === true && !cellHorizontalFill(style);
      const rotation = text && !stacked && !cellHorizontalFill(style) ? normalizeTextRotation(style.textRotation) : 0;
      const oriented = stacked || rotation !== 0;
      const resolvedAlign = style.textAlign ?? "left";
      const orientedAlign: CellLayout["orientedAlign"] = !oriented
        ? undefined
        : Math.abs(rotation) !== 90 && !stacked
          ? angledCellHorizontalAlign(style.generalAlign ? undefined : resolvedAlign, rotation, resolvedAlign)
          : style.generalAlign && !style.centerAcross && (stacked || rotation === 90)
            ? stacked ? "center" : "right"
            : resolvedAlign;
      const anchor = oriented && (stacked || Math.abs(rotation) === 90)
        ? rotatedTextVerticalAnchor({ verticalText: stacked, textRotation: rotation, verticalAlign: style.verticalAlign, verticalJustify: style.verticalJustify })
        : null;
      const orientedVerticalAlign: CellLayout["orientedVerticalAlign"] = !oriented
        ? undefined
        : anchor === "flex-start" ? "top" : anchor === "center" ? "middle" : anchor === "flex-end" ? "bottom" : effectiveVerticalAlign(style);
      const spreadAcross = style.horizontalJustify === "justify" || style.horizontalJustify === "distributed";
      // The indent, from the edge the text is aligned to (General: the
      // left); Distributed's on both sides is its spread's own. An icon-set
      // icon takes the cell's left and the value starts past it.
      const indentPx = text && !oriented && !spreadAcross ? indentPaddingPx(style.indent, indentStep) : 0;
      const indentEdge = indentPx > 0 ? cellIndentEdge(style.generalAlign ? { ...style, textAlign: undefined } : style) : "none";
      const iconRoom = text && cell?.icon && !cell.icon.iconOnly ? conditionalIconTextAllowancePx(cell.icon, padX) : 0;
      const indentLeft = (indentEdge === "left" ? indentPx : 0) + iconRoom;
      const indentRight = indentEdge === "right" ? indentPx : 0;
      const shrink = Boolean(text) && Boolean(style.shrinkToFit) && !style.wrapText && !oriented && !spreadAcross;
      const fontSize =
        typeof style.fontSize === "number" &&
        Number.isFinite(style.fontSize) &&
        style.fontSize > 0
          ? style.fontSize
          : EXPORT_FONT_SIZE_PX;
      // The grid's own font list when the sheet hands it, else the face.
      const fontFamily = style.fontStack
        ? exportCssFontStack(style.fontStack)
        : exportFontStack(style.fontFamily);
      const textColor = style.color || EXPORT_DEFAULT_TEXT_COLOR;
      const script = cellVerticalScript(style);
      const runs =
        cell?.runs && cell.runs.map((run) => run.text).join("") === text
          ? cell.runs.map((run): LayoutTextRun => {
              const size =
                typeof run.fontSize === "number" && Number.isFinite(run.fontSize) && run.fontSize > 0
                  ? run.fontSize
                  : fontSize;
              // The run's own script, else the cell's (as the grid's
              // partsWithCellScript), at the script's smaller size.
              const runScript = run.superscript ? "superscript" : run.subscript ? "subscript" : script;
              return {
                text: run.text,
                bold: run.bold ?? Boolean(style.bold),
                italic: run.italic ?? Boolean(style.italic),
                underline: Boolean(run.underline),
                strike: Boolean(run.strike),
                fontSize: runScript ? size * SPREADSHEET_SCRIPT_FONT_SCALE : size,
                fontFamily: run.fontFamily ? exportFontStack(run.fontFamily) : fontFamily,
                color: run.color || textColor,
                ...(runScript ? { baselineShift: scriptBaselineShiftPx(runScript, size) } : {}),
              };
            })
          : undefined;
      // Center Across Selection keeps the text's own underline, as the grid
      // draws it there (no rule across the cell).
      const underline = cellUnderlineKind(style);
      const accounting = style.centerAcross ? cellAccountingUnderline(style) : null;
      const shownUnderline = accounting ?? underline;
      const direction =
        text && cellTextDirection(style, text) ? cellResolvedTextDirection(style, text) : undefined;
      const guide = !picture && text ? cell?.phonetic : undefined;
      const phonetic: LayoutPhoneticGuide | undefined = guide
        ? {
            segments: guide.segments.map((segment) => ({ ...segment })),
            alignment: guide.alignment,
            bandHeight: guide.bandHeightPx,
            font: [
              guide.font.italic ? "italic" : "",
              guide.font.bold ? "bold" : "",
              `${phoneticRubyFontPx(guide.font, style.fontSize, fontSize)}px`,
              guide.font.family ? exportFontStack(guide.font.family) : fontFamily,
            ]
              .filter(Boolean)
              .join(" "),
            color: guide.font.color ?? textColor,
          }
        : undefined;
      const layout: CellLayout = {
        // Right to left, the range's first column is on the picture's right.
        x: input.rightToLeft ? totalWidth - colOffsets[ci] - width : colOffsets[ci],
        y: rowOffsets[ri],
        width,
        height,
        text,
        lines: text.split(/\r?\n/),
        wrapText: Boolean(style.wrapText),
        ...(runs ? { runs } : {}),
        borders: exportBorders(style),
        bold: Boolean(style.bold),
        italic: Boolean(style.italic),
        fontSize,
        fontFamily,
        textColor,
        backgroundColor: style.backgroundColor || null,
        textAlign: style.textAlign ?? "left",
        verticalAlign: effectiveVerticalAlign(style),
        ...(picture ? { picture: { ...picture } } : {}),
        ...(checkbox ? { checkbox } : {}),
        ...(phonetic ? { phonetic } : {}),
        ...(text && shownUnderline ? { underline: shownUnderline } : {}),
        ...(text && script && !runs ? { script } : {}),
        ...(text && !runs && cellHorizontalFill(style) ? { fill: true as const } : {}),
        ...(text && !runs && !style.wrapText && cell?.numberLayout && !text.includes("\n")
          ? { numberLayout: cell.numberLayout }
          : {}),
        ...(direction ? { direction } : {}),
        ...(text && !runs && (style.horizontalJustify === "justify" || style.horizontalJustify === "distributed")
          ? {
              horizontalSpread: style.horizontalJustify,
              ...(style.justifyLastLine ? { justifyLastLine: true } : {}),
              ...(style.horizontalJustify === "distributed" && style.indent
                ? { spreadIndent: indentPaddingPx(style.indent) }
                : {}),
            }
          : {}),
        ...(text && !runs && (style.verticalJustify === "justify" || style.verticalJustify === "distributed")
          ? { verticalSpread: style.verticalJustify }
          : {}),
        ...(() => {
          const mayOverflow =
            text !== "" &&
            !span &&
            !picture &&
            !checkbox &&
            !style.wrapText &&
            !style.shrinkToFit &&
            // A number fits its column or shows #, never runs over (Excel).
            !cell?.numeric &&
            !oriented &&
            !cellHorizontalFill(style) &&
            !(cell?.numberLayout && !runs) &&
            style.horizontalJustify !== "justify" &&
            style.horizontalJustify !== "distributed" &&
            !text.includes("\n");
          if (!mayOverflow) return {};
          // after = toward the range's later columns: the canvas's right, or
          // its left on a right-to-left sheet
          const before = freeWidth(row, col, -1);
          const after = freeWidth(row, col, 1);
          const left = input.rightToLeft ? after : before;
          const right = input.rightToLeft ? before : after;
          // (no room either side: the text is still cut at the cell's edge, not condensed)
          return { overflow: { left, right } };
        })(),
        ...(indentLeft > 0 ? { indentLeft } : {}),
        ...(indentRight > 0 ? { indentRight } : {}),
        ...(text && cell?.numeric ? { numeric: true as const } : {}),
        ...(shrink ? { shrink: true as const } : {}),
        ...(shrink && typeof style.shrunkFontSize === "number" && Number.isFinite(style.shrunkFontSize) && style.shrunkFontSize > 0
          ? { shrunkFontSize: style.shrunkFontSize }
          : {}),
        ...(rotation !== 0 ? { rotation } : {}),
        ...(stacked ? { stacked: true as const } : {}),
        ...(orientedAlign ? { orientedAlign } : {}),
        ...(orientedVerticalAlign ? { orientedVerticalAlign } : {}),
        ...(cell?.dataBar ? { dataBar: { ...cell.dataBar } } : {}),
        ...(cell?.icon ? { icon: { ...cell.icon } } : {}),
        ...(cell?.sparkline ? { sparkline: cell.sparkline } : {}),
        ...(cell?.filterButton ? { filterButton: { ...cell.filterButton } } : {}),
        ...(cell?.filterButton && input.rightToLeft ? { filterButtonAtLeft: true as const } : {}),
      };
      cellLayouts.push(layout);
      layoutAt.set(key, layout);
      if (rotation !== 0 && Math.abs(rotation) !== 90 && !span && !input.rightToLeft &&
        Object.keys(resolveBorderCss(style)).length > 0) {
        bandCells.push({ layout, row, col, angle: rotation });
      }
    }
  }
  // The bands: fill and edges slanted, the shared edge drawn once (the right
  // neighbour's slant when it is a band), level neighbours' tops run out to
  // the slanted edges' top ends (lib/spreadsheet/angled-cell).
  const bandAngleAt = new Map(bandCells.map((entry) => [`${entry.row}:${entry.col}`, entry.angle]));
  for (const { layout, row, col, angle } of bandCells) {
    const shape = spreadsheetAngledCellBand(angle, layout.width, layout.height);
    const left = layoutAt.get(`${row}:${col - 1}`);
    const right = layoutAt.get(`${row}:${col + 1}`);
    const rightNeighbourAngle = bandAngleAt.get(`${row}:${col + 1}`) ?? null;
    const edges: AngledCellEdges = {
      top: borderEdgeCss(layout.borders.top),
      bottom: borderEdgeCss(layout.borders.bottom),
      left: borderEdgeCss(layout.borders.left ?? left?.borders.right),
      right: rightNeighbourAngle !== null ? undefined : borderEdgeCss(layout.borders.right ?? right?.borders.left),
      leftNeighbourTop: bandAngleAt.has(`${row}:${col - 1}`) ? undefined : borderEdgeCss(left?.borders.top),
      rightNeighbourTop: rightNeighbourAngle === null ? borderEdgeCss(right?.borders.top) : undefined,
      rightNeighbourAngle,
    };
    layout.band = {
      shape,
      strokes: angledBandStrokes(shape, layout.width, edges),
      ...(layout.backgroundColor ? { fill: layout.backgroundColor } : {}),
    };
  }

  // The drawings over the range, at their frames from its corner (mirrored
  // with the columns on a right-to-left sheet); one wholly outside it is not
  // in the picture, and the canvas's edges cut the ones that cross them.
  const drawings: DrawingLayout[] = [];
  for (const drawing of input.drawings ?? []) {
    const { src, left, top, width, height } = drawing;
    if (
      typeof src !== "string" ||
      src === "" ||
      ![left, top, width, height].every(Number.isFinite) ||
      !(width > 0) ||
      !(height > 0) ||
      left >= totalWidth ||
      top >= totalHeight ||
      left + width <= 0 ||
      top + height <= 0
    ) {
      continue;
    }
    drawings.push({
      src,
      x: input.rightToLeft ? totalWidth - left - width : left,
      y: top,
      width,
      height,
    });
  }
  const cellPaddingX = input.cellPaddingX;

  return {
    canvasWidth: Math.max(1, totalWidth),
    canvasHeight: Math.max(1, totalHeight),
    cells: cellLayouts,
    ...(typeof cellPaddingX === "number" && Number.isFinite(cellPaddingX) && cellPaddingX >= 0
      ? { cellPaddingX }
      : {}),
    ...(drawings.length > 0 ? { drawings } : {}),
  };
}

/**
 * Build an `ExportCell` map from the raw cell model data and pre-resolved
 * display strings.  The caller provides the display string for each cell
 * (already formatted — e.g. via `resolveCellDisplay`).
 *
 * This is also PURE and unit-testable: the caller supplies all resolved values.
 */
export function buildExportCellMap(
  cells: Record<
    string,
    | {
        display?: string;
        value?: string;
        style?: {
          bold?: boolean;
          italic?: boolean;
          color?: string;
          backgroundColor?: string;
          textAlign?: "left" | "center" | "right";
          verticalAlign?: "top" | "middle" | "bottom";
          fontFamily?: string;
          fontSize?: number;
          fontStack?: string;
          tableBorderEdges?: CellBorderStyle["borderEdges"];
          wrapText?: boolean;
          shrinkToFit?: boolean;
          underline?: boolean;
          underlineStyle?: "double" | "singleAccounting" | "doubleAccounting";
          superscript?: boolean;
          subscript?: boolean;
          horizontalFill?: boolean;
          centerAcross?: boolean;
          readingOrder?: "ltr" | "rtl";
          horizontalJustify?: "justify" | "distributed";
          verticalJustify?: "justify" | "distributed";
          justifyLastLine?: boolean;
          indent?: number;
          textRotation?: number;
          verticalText?: boolean;
          generalAlign?: boolean;
          shrunkFontSize?: number;
          border?: boolean;
          borderTop?: boolean;
          borderRight?: boolean;
          borderBottom?: boolean;
          borderLeft?: boolean;
          borderEdges?: CellBorderStyle["borderEdges"];
        };
        runs?: unknown;
        phonetic?: unknown;
        kind?: unknown;
        formula?: unknown;
      }
    | undefined
  >,
  /** Pre-resolved display text keyed by "row:col". */
  displayText: Record<string, string>,
  /** The picture each cell shows as its value, keyed by "row:col" (the
   *  grid's own resolution: placed in the cell or returned by a formula). */
  pictures: Readonly<Record<string, ExportCellPicture | null | undefined>> = {},
  /** The number-format layout the grid draws a cell with, keyed by "row:col";
   *  kept only while it is the text shown (not its #### stand-in). */
  numberLayouts: Readonly<Record<string, readonly NumberFormatLayoutPart[] | undefined>> = {},
  /** The check boxes the grid draws, keyed by "row:col": whether each is
   *  checked (its computed value, as the grid reads it). */
  checkboxes: Readonly<Record<string, boolean | undefined>> = {},
  /** What else the grid draws in each cell, keyed by "row:col": a number's
   *  mark, a data bar, an icon, a sparkline, a filter button. */
  paints: Readonly<Record<string, Pick<ExportCell, "numeric" | "dataBar" | "icon" | "sparkline" | "filterButton"> | undefined>> = {},
): Record<string, ExportCell> {
  const out: Record<string, ExportCell> = {};
  // Collect all keys from both sources.
  const allKeys = new Set([
    ...Object.keys(cells),
    ...Object.keys(displayText),
    ...Object.keys(pictures),
    ...Object.keys(paints),
  ]);
  for (const key of allKeys) {
    const cell = cells[key];
    const picture = pictures[key];
    const text = picture ? "" : (displayText[key] ?? cell?.display ?? cell?.value ?? "");
    // The grid draws a cell's rich text while its value is what it shows.
    const runs = cell?.runs ? normalizeCellRuns(cell.runs, cell.value ?? "") : undefined;
    // The guide reads over the cell's own text, so it is drawn while that
    // text is what the cell shows, as on the grid.
    const phonetic =
      !picture && cell?.value === text
        ? cellPhoneticGuideLayout(cell, cell.style?.fontFamily)
        : null;
    const layoutParts = numberLayouts[key];
    const numberLayout =
      !picture &&
      layoutParts &&
      layoutParts.filter((part) => part.kind === "fill").length === 1 &&
      layoutParts.map((part) => (part.kind === "text" ? part.text : "")).join("").replace(/\s/g, "") ===
        text.replace(/\s/g, "")
        ? layoutParts
        : undefined;
    const checked = picture ? undefined : checkboxes[key];
    const paint = paints[key];
    out[key] = {
      ...(paint?.numeric && !picture ? { numeric: true } : {}),
      ...(paint?.dataBar ? { dataBar: { ...paint.dataBar } } : {}),
      ...(paint?.icon ? { icon: { ...paint.icon } } : {}),
      ...(paint?.sparkline ? { sparkline: paint.sparkline } : {}),
      ...(paint?.filterButton ? { filterButton: { ...paint.filterButton } } : {}),
      ...(picture ? { picture: { ...picture } } : {}),
      ...(typeof checked === "boolean" ? { checkbox: { checked } } : {}),
      ...(phonetic ? { phonetic } : {}),
      ...(numberLayout ? { numberLayout: numberLayout.map((part) => ({ ...part })) } : {}),
      text,
      ...(runs && cell?.value === text
        ? {
            runs: runs.map((run): ExportTextRun => {
              const style = run.style ?? {};
              const exportRun: ExportTextRun = { text: run.text };
              if (typeof style.bold === "boolean") exportRun.bold = style.bold;
              if (typeof style.italic === "boolean") exportRun.italic = style.italic;
              if (style.underline) exportRun.underline = true;
              if (style.strike) exportRun.strike = true;
              if (typeof style.color === "string" && style.color) exportRun.color = style.color;
              const size = nativeFontSizeCss(style.fontSize, style.nativeFontSize);
              if (typeof size === "number" && Number.isFinite(size)) exportRun.fontSize = size;
              if (typeof style.fontFamily === "string" && style.fontFamily) {
                exportRun.fontFamily = style.fontFamily;
              }
              if (style.superscript) exportRun.superscript = true;
              else if (style.subscript) exportRun.subscript = true;
              return exportRun;
            }),
          }
        : {}),
      style: cell?.style
        ? {
            bold: cell.style.bold,
            italic: cell.style.italic,
            fontFamily: cell.style.fontFamily,
            fontSize: cell.style.fontSize,
            color: cell.style.color,
            backgroundColor: cell.style.backgroundColor,
            textAlign: cell.style.textAlign,
            verticalAlign: cell.style.verticalAlign,
            fontStack: cell.style.fontStack,
            tableBorderEdges: cell.style.tableBorderEdges,
            wrapText: cell.style.wrapText,
            shrinkToFit: cell.style.shrinkToFit,
            underline: cell.style.underline,
            underlineStyle: cell.style.underlineStyle,
            superscript: cell.style.superscript,
            subscript: cell.style.subscript,
            horizontalFill: cell.style.horizontalFill,
            centerAcross: cell.style.centerAcross,
            readingOrder: cell.style.readingOrder,
            horizontalJustify: cell.style.horizontalJustify,
            verticalJustify: cell.style.verticalJustify,
            justifyLastLine: cell.style.justifyLastLine,
            indent: cell.style.indent,
            textRotation: cell.style.textRotation,
            verticalText: cell.style.verticalText,
            generalAlign: cell.style.generalAlign,
            shrunkFontSize: cell.style.shrunkFontSize,
            border: cell.style.border,
            borderTop: cell.style.borderTop,
            borderRight: cell.style.borderRight,
            borderBottom: cell.style.borderBottom,
            borderLeft: cell.style.borderLeft,
            borderEdges: cell.style.borderEdges,
          }
        : undefined,
    };
  }
  return out;
}

// ---------------------------------------------------------------------------
// Canvas draw (browser-only; structured as a separate function for mocking)
// ---------------------------------------------------------------------------

/**
 * Interface for a 2D canvas context — the subset we use — so tests can supply
 * a lightweight mock without needing a real canvas.
 *
 * `fillStyle` / `strokeStyle` accept the full CanvasRenderingContext2D union
 * (`string | CanvasGradient | CanvasPattern`) so a real context is assignable
 * here without a cast. Tests only ever assign plain strings, which is allowed
 * since `string` is assignable to the union.
 */
export interface CanvasCtx2D {
  fillStyle: string | CanvasGradient | CanvasPattern;
  strokeStyle: string | CanvasGradient | CanvasPattern;
  lineWidth: number;
  font: string;
  textAlign: CanvasTextAlign;
  textBaseline: CanvasTextBaseline;
  /** Optional: the base direction text is laid out in (a cell's reading
   *  order). */
  direction?: CanvasDirection;
  fillRect(x: number, y: number, w: number, h: number): void;
  strokeRect(x: number, y: number, w: number, h: number): void;
  fillText(text: string, x: number, y: number, maxWidth?: number): void;
  /** Optional: a wrapped cell breaks its lines by measured width; the font's
   *  line box (ascent and descent) places turned and stacked text. */
  measureText?(text: string): { width: number; fontBoundingBoxAscent?: number; fontBoundingBoxDescent?: number };
  /** Optional: draws the cells' picture values and the drawings. */
  drawImage?(image: CanvasImageSource, dx: number, dy: number, dw: number, dh: number): void;
  /** Optional: keep a cell's text inside the cell, as the grid clips it. */
  save?(): void;
  restore?(): void;
  beginPath?(): void;
  rect?(x: number, y: number, w: number, h: number): void;
  clip?(): void;
  /** Optional: a check box's tick. */
  moveTo?(x: number, y: number): void;
  lineTo?(x: number, y: number): void;
  stroke?(): void;
  /** Optional: turned text, angled bands, data bars' gradients and axes,
   *  sparklines and filter buttons. */
  translate?(x: number, y: number): void;
  rotate?(angle: number): void;
  closePath?(): void;
  fill?(): void;
  setLineDash?(segments: number[]): void;
  lineCap?: CanvasLineCap;
  lineJoin?: CanvasLineJoin;
  createLinearGradient?(x0: number, y0: number, x1: number, y1: number): CanvasGradient;
}

/** The side of a drawn check box, the browser control's 13 px. */
const EXPORT_CHECKBOX_SIZE = 13;
/** A checked box's fill, the grid control's default accent. */
const EXPORT_CHECKBOX_ACCENT = "#0075ff";

/** A check box centred in its cell, as the grid draws the cell's control. */
function drawCellCheckbox(ctx: CanvasCtx2D, cell: CellLayout, checked: boolean): void {
  const size = Math.min(EXPORT_CHECKBOX_SIZE, cell.width - 2, cell.height - 2);
  if (!(size > 3)) return;
  const x = Math.round(cell.x + (cell.width - size) / 2) + 0.5;
  const y = Math.round(cell.y + (cell.height - size) / 2) + 0.5;
  ctx.lineWidth = 1;
  if (checked) {
    ctx.fillStyle = EXPORT_CHECKBOX_ACCENT;
    ctx.fillRect(x - 0.5, y - 0.5, size + 1, size + 1);
    if (ctx.beginPath && ctx.moveTo && ctx.lineTo && ctx.stroke) {
      ctx.strokeStyle = "#ffffff";
      ctx.lineWidth = Math.max(1.5, size / 7);
      ctx.beginPath();
      ctx.moveTo(x + size * 0.22, y + size * 0.52);
      ctx.lineTo(x + size * 0.42, y + size * 0.72);
      ctx.lineTo(x + size * 0.78, y + size * 0.3);
      ctx.stroke();
      ctx.lineWidth = 1;
    }
    return;
  }
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(x, y, size, size);
  ctx.strokeStyle = "#767676";
  ctx.strokeRect(x, y, size, size);
}

/** A cell picture decoded and ready to draw, keyed by its `src`. */
export interface LoadedCellPicture {
  image: CanvasImageSource;
  width: number;
  height: number;
}

/**
 * Where a picture lands in its cell: inside the cell's 1px inset, scaled to
 * fit keeping its aspect ratio and placed along the object-position keywords,
 * the box the grid's `object-fit: contain` image takes. Null when there is
 * nothing to draw.
 */
export function fitCellPicture(
  cell: { x: number; y: number; width: number; height: number },
  natural: { width: number; height: number },
  position = "center bottom",
): { x: number; y: number; width: number; height: number } | null {
  const boxX = cell.x + 1;
  const boxY = cell.y + 1;
  const boxW = cell.width - 2;
  const boxH = cell.height - 2;
  if (
    !(boxW > 0) ||
    !(boxH > 0) ||
    !(natural.width > 0) ||
    !(natural.height > 0) ||
    !Number.isFinite(natural.width) ||
    !Number.isFinite(natural.height)
  ) {
    return null;
  }
  const scale = Math.min(boxW / natural.width, boxH / natural.height);
  const width = natural.width * scale;
  const height = natural.height * scale;
  const [horizontal = "center", vertical = "center"] = position.trim().split(/\s+/);
  const x =
    horizontal === "left"
      ? boxX
      : horizontal === "right"
        ? boxX + boxW - width
        : boxX + (boxW - width) / 2;
  const y =
    vertical === "top"
      ? boxY
      : vertical === "bottom"
        ? boxY + boxH - height
        : boxY + (boxH - height) / 2;
  return { x, y, width, height };
}

/**
 * Decode every picture a layout draws (the cells' picture values and the
 * drawings over the range), once per distinct source. Resolves to null when
 * any of them cannot be decoded, so a picture is never silently left out of
 * the copy. Browser-only (`Image`).
 */
export async function loadLayoutPictures(
  layout: RangeLayout,
): Promise<Map<string, LoadedCellPicture> | null> {
  const sources = new Set<string>();
  for (const cell of layout.cells) if (cell.picture?.src) sources.add(cell.picture.src);
  for (const drawing of layout.drawings ?? []) sources.add(drawing.src);
  const loaded = new Map<string, LoadedCellPicture>();
  if (sources.size === 0) return loaded;
  if (typeof Image === "undefined") return null;
  try {
    await Promise.all(
      [...sources].map(async (src) => {
        const image = new Image();
        await new Promise<void>((resolve, reject) => {
          image.onload = () => resolve();
          image.onerror = () => reject(new Error("cell picture failed to load"));
          // A picture stored beside the page is drawn from its picture route.
          image.src = pictureObjectDisplaySrc(src);
        });
        if (typeof image.decode === "function") await image.decode();
        if (!(image.naturalWidth > 0) || !(image.naturalHeight > 0)) {
          throw new Error("cell picture has no size");
        }
        loaded.set(src, { image, width: image.naturalWidth, height: image.naturalHeight });
      }),
    );
  } catch {
    return null;
  }
  return loaded;
}

/** Break one hard line of a wrapped cell at the width available, by words
 *  where the text has them and by characters where it does not (CJK). */
function wrapLine(ctx: CanvasCtx2D, line: string, maxWidth: number): string[] {
  if (!ctx.measureText || !line) return [line];
  const fits = (text: string) => ctx.measureText!(text).width <= maxWidth;
  if (fits(line)) return [line];
  const out: string[] = [];
  const units = line.includes(" ") ? splitBehind(line, /(?:)/, AFTER_SPACE) : Array.from(line);
  let current = "";
  for (const unit of units) {
    const candidate = current + unit;
    if (current && !fits(candidate.trimEnd())) {
      out.push(current.trimEnd());
      current = unit;
    } else {
      current = candidate;
    }
  }
  if (current) out.push(current.trimEnd());
  return out;
}

/**
 * Draw one line spread across `width` from `left` (XA Justify / Distributed):
 * the extra space goes between words, or between characters when the line
 * has no spaces (East Asian text) or the alignment is Distributed and the
 * line is one word. A single character is centred.
 */
function drawSpreadLine(
  ctx: CanvasCtx2D,
  line: string,
  left: number,
  width: number,
  y: number,
  distributed: boolean,
  measure: (text: string) => number,
): void {
  const text = line.trim();
  const words = text.split(/\s+/).filter(Boolean);
  // Distributed: Excel's words (one centred) or, with CJK, its characters
  // (distributedLineUnits); Justify: the words, or a single word's characters.
  const units = distributed
    ? distributedLineUnits(text).units
    : words.length < 2 && !text.includes(" ") ? Array.from(text) : words;
  const previousAlign = ctx.textAlign;
  ctx.textAlign = "left";
  if (units.length < 2) {
    ctx.textAlign = "center";
    ctx.fillText(text, left + width / 2, y, width);
    ctx.textAlign = previousAlign;
    return;
  }
  const widths = units.map((unit) => measure(unit));
  const used = widths.reduce((sum, value) => sum + value, 0);
  const gap = Math.max(0, (width - used) / (units.length - 1));
  let x = left;
  units.forEach((unit, index) => {
    ctx.fillText(unit, x, y);
    x += widths[index] + gap;
  });
  ctx.textAlign = previousAlign;
}

function runFont(run: LayoutTextRun): string {
  return [run.italic ? "italic" : "", run.bold ? "bold" : "", `${run.fontSize}px`, cssFontFamilyList(run.fontFamily)]
    .filter(Boolean)
    .join(" ");
}

/** A run's drawn width; an estimate where the context cannot measure. */
function runWidth(ctx: CanvasCtx2D, run: LayoutTextRun): number {
  if (!ctx.measureText) return run.text.length * run.fontSize * 0.6;
  ctx.font = runFont(run);
  return ctx.measureText(run.text).width;
}

/** A cell's rich text as drawn lines of runs: one per hard line, and a
 *  wrapped cell breaks each at its width by words, or characters (CJK). */
function richTextLines(
  ctx: CanvasCtx2D,
  runs: readonly LayoutTextRun[],
  wrap: boolean,
  maxWidth: number,
): LayoutTextRun[][] {
  const hard: LayoutTextRun[][] = [[]];
  for (const run of runs) {
    run.text.split(/\r?\n/).forEach((part, index) => {
      if (index > 0) hard.push([]);
      if (part) hard[hard.length - 1].push({ ...run, text: part });
    });
  }
  if (!wrap || !ctx.measureText) return hard;
  const out: LayoutTextRun[][] = [];
  for (const line of hard) {
    const spaced = line.some((run) => /\s/.test(run.text));
    let current: LayoutTextRun[] = [];
    let width = 0;
    for (const run of line) {
      for (const unit of spaced ? splitBehind(run.text, /(?:)/, AFTER_SPACE) : Array.from(run.text)) {
        const piece = { ...run, text: unit };
        const unitWidth = runWidth(ctx, { ...piece, text: unit.trimEnd() });
        if (current.length > 0 && width + unitWidth > maxWidth) {
          out.push(current);
          current = [];
          width = 0;
        }
        const last = current[current.length - 1];
        if (last && runFont(last) === runFont(piece) && last.color === piece.color && last.underline === piece.underline && last.strike === piece.strike && last.baselineShift === piece.baselineShift) {
          current[current.length - 1] = { ...last, text: last.text + unit };
        } else {
          current.push(piece);
        }
        width += runWidth(ctx, piece);
      }
    }
    out.push(current);
  }
  return out.map((line) =>
    line.length > 0
      ? [...line.slice(0, -1), { ...line[line.length - 1], text: line[line.length - 1].text.trimEnd() }]
      : line,
  );
}

/** The middle of a cell's first text line: its block of `lineCount` lines
 *  stands at the top, middle or bottom of the cell (its vertical alignment,
 *  inset as the grid insets it), in what is left under a shown phonetic
 *  guide's band. */
function firstLineMiddle(cell: CellLayout, lineCount: number, lineHeight: number): number {
  const band = cell.phonetic ? Math.min(cell.phonetic.bandHeight, cell.height / 2) : 0;
  const block = lineCount * lineHeight;
  const blockTop =
    cell.verticalAlign === "top"
      ? cell.y + band + EXPORT_CELL_PADDING_Y
      : cell.verticalAlign === "middle"
        ? cell.y + band + (cell.height - band - block) / 2
        : cell.y + cell.height - EXPORT_CELL_PADDING_Y - block;
  return blockTop + lineHeight / 2;
}

/**
 * Draw a cell's phonetic guide in the band over its text: each reading over
 * its base characters (Left / Center / Distributed), or all of them run
 * together from where the text starts (No control) — the grid's layout of the
 * guide (live audit B388). Base widths are measured in the cell's own font.
 */
function drawPhoneticGuide(
  ctx: CanvasCtx2D,
  cell: CellLayout,
  guide: LayoutPhoneticGuide,
  padX = EXPORT_CELL_PADDING_X,
): void {
  const baseFont = [cell.italic ? "italic" : "", cell.bold ? "bold" : "", `${cell.fontSize}px`, cell.fontFamily]
    .filter(Boolean)
    .join(" ");
  ctx.font = baseFont;
  const measure = (text: string) =>
    ctx.measureText ? ctx.measureText(text).width : text.length * cell.fontSize * 0.6;
  const widths = guide.segments.map((segment) => measure(segment.base));
  const total = widths.reduce((sum, width) => sum + width, 0);
  let x =
    cell.textAlign === "right"
      ? cell.x + cell.width - padX - total
      : cell.textAlign === "center"
        ? cell.x + cell.width / 2 - total / 2
        : cell.x + padX;
  const y = cell.y + Math.min(guide.bandHeight, cell.height / 2) / 2;
  ctx.font = guide.font;
  ctx.fillStyle = guide.color;
  ctx.textBaseline = "middle";
  if (guide.alignment === "noControl") {
    ctx.textAlign = "left";
    ctx.fillText(guide.segments.map((segment) => segment.ruby ?? "").join(""), x, y);
    return;
  }
  guide.segments.forEach((segment, index) => {
    const width = widths[index];
    if (segment.ruby) {
      const chars = Array.from(segment.ruby);
      if (guide.alignment === "distributed" && chars.length > 1) {
        // Spread over the base, one reading character per equal share.
        ctx.textAlign = "center";
        chars.forEach((char, at) => ctx.fillText(char, x + ((at + 0.5) * width) / chars.length, y));
      } else if (guide.alignment === "center") {
        ctx.textAlign = "center";
        ctx.fillText(segment.ruby, x + width / 2, y);
      } else {
        ctx.textAlign = "left";
        ctx.fillText(segment.ruby, x, y);
      }
    }
    x += width;
  });
}

/** Draw a cell's rich text run by run, each in its own face and colour, the
 *  lines aligned and stacked as a plain cell's are (B338). */
function drawRichText(
  ctx: CanvasCtx2D,
  cell: CellLayout,
  runs: readonly LayoutTextRun[],
  insets: { left: number; right: number } = { left: EXPORT_CELL_PADDING_X, right: EXPORT_CELL_PADDING_X },
): void {
  const maxWidth = Math.max(1, cell.width - insets.left - insets.right);
  const lines = richTextLines(ctx, runs, cell.wrapText, maxWidth);
  const tallest = Math.max(cell.fontSize, ...runs.map((run) => run.fontSize));
  const lineHeight = tallest * SPREADSHEET_WRAP_LINE_HEIGHT;
  const firstY = firstLineMiddle(cell, lines.length, lineHeight);
  ctx.textBaseline = "middle";
  ctx.textAlign = "left";
  lines.forEach((line, index) => {
    const widths = line.map((run) => runWidth(ctx, run));
    const total = widths.reduce((sum, width) => sum + width, 0);
    // A line that may run over its neighbours (cell.overflow) is drawn at its
    // own width and cut where they end, as Excel draws it; one that may not
    // (wrapped, shrink to fit) is drawn condensed to fit the cell.
    const squeeze = !cell.overflow && !cell.shrink && total > maxWidth ? maxWidth / total : 1;
    const drawn = total * squeeze;
    let x =
      cell.textAlign === "right"
        ? cell.x + cell.width - insets.right - drawn
        : cell.textAlign === "center"
          ? cell.x + (insets.left + cell.width - insets.right) / 2 - drawn / 2
          : cell.x + insets.left;
    const y = firstY + index * lineHeight;
    line.forEach((run, runIndex) => {
      const width = widths[runIndex] * squeeze;
      // A raised or lowered run (the 2 of H2O) moves off the line's middle.
      const runY = y + (run.baselineShift ?? 0);
      ctx.font = runFont(run);
      ctx.fillStyle = run.color;
      ctx.fillText(run.text, x, runY, Math.max(1, width));
      const rule = Math.max(1, Math.round(run.fontSize / 14));
      if (run.underline) ctx.fillRect(x, runY + Math.round(run.fontSize * 0.45), width, rule);
      if (run.strike) ctx.fillRect(x, runY, width, rule);
      x += width;
    });
  });
  // The runs carry their own underlines; the cell's accounting rule runs
  // across it under the last line.
  if (cell.underline === "singleAccounting" || cell.underline === "doubleAccounting") {
    drawCellUnderline(ctx, cell, [{ x: cell.x, y: firstY + (lines.length - 1) * lineHeight, width: cell.width }], tallest);
  }
}

/**
 * A cell's own underline, as the grid draws it (live audit B400): Single and
 * Double under each line's characters; Single and Double Accounting a rule
 * across the whole cell, under the last line and below its descenders.
 * `lines` are the drawn lines' extents, `y` each one's middle.
 */
function drawCellUnderline(
  ctx: CanvasCtx2D,
  cell: CellLayout,
  lines: ReadonlyArray<{ x: number; y: number; width: number }>,
  fontPx: number,
): void {
  const kind = cell.underline;
  if (!kind || lines.length === 0) return;
  const rule = Math.max(1, Math.round(fontPx / 14));
  const double = kind === "double" || kind === "doubleAccounting";
  ctx.fillStyle = cell.textColor;
  if (kind === "singleAccounting" || kind === "doubleAccounting") {
    const y = lines[lines.length - 1].y + Math.round(fontPx * 0.6);
    ctx.fillRect(cell.x, y, cell.width, rule);
    if (double) ctx.fillRect(cell.x, y + rule * 2, cell.width, rule);
    return;
  }
  for (const line of lines) {
    const y = line.y + Math.round(fontPx * 0.45);
    ctx.fillRect(line.x, y, line.width, rule);
    if (double) ctx.fillRect(line.x, y + rule * 2, line.width, rule);
  }
}

/** A cell's canvas font at `size` px. */
function cellFont(cell: CellLayout, size: number): string {
  return [cell.italic ? "italic" : "", cell.bold ? "bold" : "", `${size}px`, cell.fontFamily].filter(Boolean).join(" ");
}

/** The font's line box (the `normal` line height CSS lays a line in) and its
 *  baseline from the box's top, in the context's current font. */
function fontLineBox(ctx: CanvasCtx2D, size: number): { height: number; baseline: number } {
  const metrics = ctx.measureText?.("Hg");
  const ascent = metrics?.fontBoundingBoxAscent;
  const descent = metrics?.fontBoundingBoxDescent;
  if (typeof ascent === "number" && typeof descent === "number" && Number.isFinite(ascent + descent) && ascent + descent > 0) {
    return { height: ascent + descent, baseline: ascent };
  }
  return { height: size * 1.2, baseline: size * 0.95 };
}

/** Along a span from `start` to `end`, where a block `size` long stands. */
function placeAlong(start: number, end: number, size: number, at: "start" | "middle" | "end"): number {
  return at === "start" ? start : at === "end" ? end - size : start + (end - start - size) / 2;
}

/**
 * Turned or stacked text, as the grid and the page draw it:
 * - an angle (1-89 either way) is the turned line box Excel places
 *   (angledCellTextBox), in the cell or along its band;
 * - a quarter turn lays the line down the cell (90 reads upward, -90
 *   downward), placed by the cell's alignment, Wrap Text breaking it at the
 *   cell's height into columns;
 * - Vertical Text stacks the letters upright a line apart, a column per line
 *   (East Asian text right to left).
 */
function drawOrientedText(ctx: CanvasCtx2D, cell: CellLayout, padX: number): void {
  const size = cell.fontSize;
  ctx.font = cellFont(cell, size);
  ctx.fillStyle = cell.textColor;
  const measure = (text: string) => (ctx.measureText ? ctx.measureText(text).width : text.length * size * 0.6);
  const box = fontLineBox(ctx, size);
  const turn = Boolean(ctx.save && ctx.restore && ctx.translate && ctx.rotate);
  const align = cell.orientedAlign ?? cell.textAlign;
  const across = align === "left" ? "start" : align === "right" ? "end" : "middle";
  const vertical = cell.orientedVerticalAlign ?? cell.verticalAlign;
  const down = vertical === "top" ? "start" : vertical === "middle" ? "middle" : "end";
  const left = cell.x + padX;
  const right = cell.x + cell.width - padX;
  const top = cell.y + EXPORT_CELL_PADDING_Y;
  const bottom = cell.y + cell.height - EXPORT_CELL_PADDING_Y;
  ctx.textAlign = "left";
  if (cell.stacked) {
    ctx.textAlign = "center";
    ctx.textBaseline = "middle";
    const pitch = box.height;
    const columns = cell.lines.map((line) => Array.from(line.replace(/[ \u3000]+$/u, "")));
    const eastAsian = /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af\uf900-\ufaff]/u.test(cell.text);
    const blockWidth = columns.length * pitch;
    const blockHeight = Math.max(0, ...columns.map((chars) => chars.length)) * pitch;
    const x0 = placeAlong(left, right, blockWidth, across);
    const y0 = placeAlong(top, bottom, blockHeight, down);
    columns.forEach((chars, column) => {
      const columnX = eastAsian ? x0 + blockWidth - (column + 1) * pitch : x0 + column * pitch;
      chars.forEach((char, at) => ctx.fillText(char, columnX + pitch / 2, y0 + at * pitch + size / 2));
    });
    return;
  }
  const angle = cell.rotation ?? 0;
  ctx.textBaseline = "alphabetic";
  if (Math.abs(angle) === 90) {
    // Unwrapped, the line is one (its breaks are spaces, nowrap); wrapped, it
    // breaks at the cell's height.
    const length = Math.max(1, bottom - top);
    const lines = cell.wrapText ? cell.lines.flatMap((line) => wrapLine(ctx, line, length)) : [cell.lines.join(" ")];
    const thick = box.height;
    const blockWidth = lines.length * thick;
    const blockLength = Math.max(0, ...lines.map(measure));
    const x0 = placeAlong(left, right, blockWidth, across);
    const y0 = placeAlong(top, bottom, blockLength, down);
    lines.forEach((line, index) => {
      if (!turn) {
        ctx.fillText(line, x0, y0 + box.baseline);
        return;
      }
      ctx.save!();
      if (angle === -90) {
        // Read downward, the glyphs' tops to the right; the first line on the right.
        ctx.translate!(x0 + blockWidth - index * thick, y0);
        ctx.rotate!(Math.PI / 2);
      } else {
        // Read upward from the foot, the glyphs' tops to the left; the first line on the left.
        ctx.translate!(x0 + index * thick, y0 + blockLength);
        ctx.rotate!(-Math.PI / 2);
      }
      ctx.fillText(line, 0, box.baseline);
      ctx.restore!();
    });
    return;
  }
  const text = cell.lines.join(" ");
  const placed = angledCellTextBox({
    mode: cell.band ? "band" : "rect",
    angle,
    width: cell.width,
    height: cell.height,
    textWidth: measure(text),
    fontSize: size,
    align: cell.orientedAlign ?? "left",
    verticalAlign: cell.orientedVerticalAlign ?? cell.verticalAlign,
  });
  // The line box is placed by its top-left corner before it turns; the
  // glyphs stand in it as CSS centres them in their line.
  const baseline = (placed.lineHeight - box.height) / 2 + box.baseline;
  if (!turn) {
    ctx.fillText(text, cell.x + placed.x, cell.y + placed.y + baseline);
    return;
  }
  ctx.save!();
  ctx.translate!(cell.x + placed.x, cell.y + placed.y);
  ctx.rotate!((placed.rotate * Math.PI) / 180);
  ctx.fillText(text, 0, baseline);
  ctx.restore!();
}

/** Shrink to Fit: the cell at the size its text fits at (Excel shrinks the
 *  font, never the glyphs' width): the caller's fitted size, else measured
 *  as the grid fits it, a whole or half pixel; rich text takes every run to
 *  the one scale. */
function shrunkCell(ctx: CanvasCtx2D, cell: CellLayout, padX: number): CellLayout {
  const room = cell.width - 2 * padX - (cell.indentLeft ?? 0) - (cell.indentRight ?? 0);
  if (cell.runs) {
    const width = cell.runs.reduce((sum, run) => sum + runWidth(ctx, run), 0);
    const scale = shrinkToFitFontScale(width, room);
    if (scale >= 1) return cell;
    return {
      ...cell,
      runs: cell.runs.map((run) => ({
        ...run,
        fontSize: run.fontSize * scale,
        ...(run.baselineShift !== undefined ? { baselineShift: run.baselineShift * scale } : {}),
      })),
    };
  }
  if (cell.shrunkFontSize !== undefined) return { ...cell, fontSize: cell.shrunkFontSize };
  const drawSize = cell.script ? cell.fontSize * SPREADSHEET_SCRIPT_FONT_SCALE : cell.fontSize;
  ctx.font = cellFont(cell, drawSize);
  const widest = Math.max(0, ...cell.lines.map((line) => (ctx.measureText ? ctx.measureText(line).width : line.length * drawSize * 0.6)));
  const scale = shrinkToFitFontScale(widest, room);
  if (scale >= 1) return cell;
  return { ...cell, fontSize: Math.max(4, Math.floor(cell.fontSize * scale * 2) / 2) };
}

/** A conditional format's data bar in Excel's box (DATA_BAR_BOX): its place
 *  and length shares of the box, a gradient fading away from the axis, its
 *  border, and the dashed zero axis (the grid's canvas draws it so). */
function drawDataBar(ctx: CanvasCtx2D, cell: CellLayout, bar: ConditionalDataBar): void {
  const span = Math.max(0, cell.width - 2 * DATA_BAR_BOX.side);
  const x = cell.x + DATA_BAR_BOX.side + (bar.startPercent / 100) * span;
  const width = (bar.widthPercent / 100) * span;
  const y = cell.y + DATA_BAR_BOX.top;
  const height = Math.max(0, cell.height - DATA_BAR_BOX.top - DATA_BAR_BOX.bottom);
  if (width > 0 && height > 0) {
    const gradient = bar.gradient && ctx.createLinearGradient
      ? ctx.createLinearGradient(bar.direction === "negative" ? x + width : x, 0, bar.direction === "negative" ? x : x + width, 0)
      : null;
    if (gradient) {
      gradient.addColorStop(0, bar.color);
      gradient.addColorStop(1, dataBarFadedColor(bar.color));
      ctx.fillStyle = gradient;
    } else {
      ctx.fillStyle = bar.color;
    }
    ctx.fillRect(x, y, width, height);
    if (bar.borderColor) {
      ctx.strokeStyle = bar.borderColor;
      ctx.lineWidth = 1;
      ctx.strokeRect(x + 0.5, y + 0.5, Math.max(0, width - 1), Math.max(0, height - 1));
    }
  }
  if (bar.axisColor && ctx.beginPath && ctx.moveTo && ctx.lineTo && ctx.stroke) {
    const axisX = Math.round(cell.x + DATA_BAR_BOX.side + (bar.axisPercent / 100) * span) + 0.5;
    ctx.strokeStyle = bar.axisColor;
    ctx.lineWidth = 1;
    ctx.setLineDash?.([3, 3]);
    ctx.beginPath();
    ctx.moveTo(axisX, cell.y + 2);
    ctx.lineTo(axisX, cell.y + cell.height - 2);
    ctx.stroke();
    ctx.setLineDash?.([]);
  }
}

/** The icon's side, px: the grid's and the page's 15. */
const EXPORT_ICON_SIZE = 15;

/** An icon-set icon at the cell's left (2 px in), standing by the cell's
 *  vertical alignment inside its 2 px band, as the grid draws it. */
function drawCellIcon(ctx: CanvasCtx2D, cell: CellLayout, icon: ExportCellIcon): void {
  if (!icon.image || !ctx.drawImage) return;
  const y =
    cell.verticalAlign === "top"
      ? cell.y + 2
      : cell.verticalAlign === "middle"
        ? cell.y + (cell.height - EXPORT_ICON_SIZE) / 2
        : cell.y + cell.height - 2 - EXPORT_ICON_SIZE;
  ctx.drawImage(icon.image, cell.x + 2.5, y, EXPORT_ICON_SIZE, EXPORT_ICON_SIZE);
}

/** The sparkline palette's defaults (SpreadsheetSparklineGlyph). */
const SPARKLINE_COLOR = "#0d9488";
const SPARKLINE_NEGATIVE = "#dc2626";

/**
 * A sparkline as the cell's background (SparklineGlyph's drawing): a line 4
 * px in from the top and foot and 2 px from the sides, columns and win/loss
 * 2 px all round; the plot from the shared geometry (sparklinePoints), the
 * line at its weight, the markers as diamonds of their own size.
 */
function drawSparkline(ctx: CanvasCtx2D, cell: CellLayout, entry: ExportSparkline): void {
  const { sparkline, values, axisBounds } = entry;
  const insetY = sparkline.type === "line" ? 4 : 2;
  const box = { x: cell.x + 2, y: cell.y + insetY, width: cell.width - 4, height: cell.height - 2 * insetY };
  if (!(box.width > 0) || !(box.height > 0)) return;
  const W = 80;
  const H = 18;
  const model = sparklinePoints([...values], sparkline.type, W, H, {
    displayEmptyCellsAs: sparkline.displayEmptyCellsAs,
    includeZero: sparkline.displayXAxis,
    minimum: axisBounds?.minimum,
    maximum: axisBounds?.maximum,
    customMinimum: sparkline.minAxisType === "custom",
    customMaximum: sparkline.maxAxisType === "custom",
  });
  const px = (x: number) => box.x + (x / W) * box.width;
  const py = (y: number) => box.y + (y / H) * box.height;
  const color = sparkline.color || SPARKLINE_COLOR;
  const negative = sparkline.negativeColor || SPARKLINE_NEGATIVE;
  const plotted = model.type === "line" ? model.pointValues : model.barValues;
  const minimum = plotted.length ? Math.min(...plotted) : 0;
  const maximum = plotted.length ? Math.max(...plotted) : 0;
  // Excel's precedence: high, low, first, last, negative, then markers.
  const pointColor = (value: number, ordinal: number): string | null => {
    if (sparkline.high && value === maximum) return sparkline.highColor || color;
    if (sparkline.low && value === minimum) return sparkline.lowColor || color;
    if (sparkline.first && ordinal === 0) return sparkline.firstColor || color;
    if (sparkline.last && ordinal === plotted.length - 1) return sparkline.lastColor || color;
    if (sparkline.negative && value < 0) return negative;
    if (sparkline.markers) return sparkline.markerColor || color;
    return null;
  };
  const paths = Boolean(ctx.beginPath && ctx.moveTo && ctx.lineTo && ctx.stroke);
  if (sparkline.displayXAxis && model.zeroY !== null && paths) {
    ctx.strokeStyle = sparkline.axisColor || "#94a3b8";
    ctx.lineWidth = 0.8;
    ctx.beginPath!();
    ctx.moveTo!(box.x, py(model.zeroY));
    ctx.lineTo!(box.x + box.width, py(model.zeroY));
    ctx.stroke!();
  }
  if (model.type === "line") {
    const strokePx = sparklineStrokeWidthPx(sparkline);
    if (paths) {
      ctx.strokeStyle = color;
      ctx.lineWidth = strokePx;
      const previousJoin = ctx.lineJoin;
      const previousCap = ctx.lineCap;
      if (previousJoin !== undefined) ctx.lineJoin = "round";
      if (previousCap !== undefined) ctx.lineCap = "round";
      for (const segment of model.segments) {
        if (segment.length < 2) continue;
        ctx.beginPath!();
        segment.forEach((point, index) => (index === 0 ? ctx.moveTo!(px(point.x), py(point.y)) : ctx.lineTo!(px(point.x), py(point.y))));
        ctx.stroke!();
      }
      if (previousJoin !== undefined) ctx.lineJoin = previousJoin;
      if (previousCap !== undefined) ctx.lineCap = previousCap;
    }
    const half = sparklineMarkerDiagonalPx(sparkline) / 2;
    model.points.forEach((point, index) => {
      const markerColor = pointColor(model.pointValues[index], index);
      if (!markerColor && model.points.length !== 1) return;
      const x = px(point.x);
      const y = py(point.y);
      if (!markerColor) {
        // A lone point with no marker: a dot of twice the line.
        ctx.fillStyle = color;
        ctx.fillRect(x - strokePx, y - strokePx, strokePx * 2, strokePx * 2);
        return;
      }
      ctx.fillStyle = markerColor;
      if (paths && ctx.closePath && ctx.fill) {
        ctx.beginPath!();
        ctx.moveTo!(x, y - half);
        ctx.lineTo!(x + half, y);
        ctx.lineTo!(x, y + half);
        ctx.lineTo!(x - half, y);
        ctx.closePath();
        ctx.fill();
      } else {
        ctx.fillRect(x - half / 2, y - half / 2, half, half);
      }
    });
    return;
  }
  model.bars.forEach((bar, index) => {
    ctx.fillStyle = pointColor(model.barValues[index], index) || (sparkline.negative && bar.positive === false ? negative : color);
    ctx.fillRect(px(bar.x), py(bar.y), (bar.width / W) * box.width, (bar.height / H) * box.height);
  });
}

/**
 * A header's filter button as the window draws it (`.tableFilterButton`,
 * Excel's AutoFilter button, XLS-A050): an 18 px square 3 px in from the
 * cell's end and 2 px above its foot, grey-edged on a light gradient, with
 * the drop-down triangle; a filtered or sorted column's in green with a
 * funnel or the sort's arrow.
 */
function drawFilterButton(ctx: CanvasCtx2D, cell: CellLayout, button: ExportFilterButton, atLeft: boolean): void {
  const width = Math.max(6, Math.min(18, cell.width - 9));
  const height = 18;
  const x = atLeft ? cell.x + 3 : cell.x + cell.width - 3 - width;
  const y = cell.y + cell.height - 2 - height;
  const active = button.active === true || button.state !== "arrow";
  const clipped = Boolean(ctx.save && ctx.restore && ctx.beginPath && ctx.rect && ctx.clip);
  if (clipped) {
    ctx.save!();
    ctx.beginPath!();
    ctx.rect!(cell.x, cell.y, cell.width, cell.height);
    ctx.clip!();
  }
  const face = !active && ctx.createLinearGradient ? ctx.createLinearGradient(0, y, 0, y + height) : null;
  if (face) {
    face.addColorStop(0, "#fdfdfd");
    face.addColorStop(1, "#ececec");
    ctx.fillStyle = face;
  } else {
    ctx.fillStyle = active ? "#eaf4ed" : "#f4f4f4";
  }
  ctx.fillRect(x, y, width, height);
  ctx.strokeStyle = active ? "#15803d" : "#ababab";
  ctx.lineWidth = 1;
  ctx.strokeRect(x + 0.5, y + 0.5, width - 1, height - 1);
  const ink = active ? "#116530" : "#444444";
  const cx = x + width / 2;
  const cy = y + height / 2;
  const paths = Boolean(ctx.beginPath && ctx.moveTo && ctx.lineTo && ctx.closePath && ctx.fill && ctx.stroke);
  if (paths && button.state === "filtered") {
    // The funnel (12 px, a 24 px drawing at half scale).
    const u = 0.5;
    const ox = cx - 6;
    const oy = cy - 6;
    ctx.strokeStyle = ink;
    ctx.lineWidth = 1;
    ctx.beginPath!();
    ctx.moveTo!(ox + 22 * u, oy + 3 * u);
    ctx.lineTo!(ox + 2 * u, oy + 3 * u);
    ctx.lineTo!(ox + 10 * u, oy + 12.46 * u);
    ctx.lineTo!(ox + 10 * u, oy + 19 * u);
    ctx.lineTo!(ox + 14 * u, oy + 21 * u);
    ctx.lineTo!(ox + 14 * u, oy + 12.46 * u);
    ctx.closePath!();
    ctx.stroke!();
  } else if (paths && (button.state === "ascending" || button.state === "descending")) {
    // The sort's arrow beside the drop-down's triangle.
    const up = button.state === "descending";
    ctx.strokeStyle = ink;
    ctx.fillStyle = ink;
    ctx.lineWidth = 1;
    ctx.beginPath!();
    ctx.moveTo!(cx - 3, cy - 5);
    ctx.lineTo!(cx - 3, cy + 5);
    ctx.stroke!();
    ctx.beginPath!();
    if (up) {
      ctx.moveTo!(cx - 5.5, cy - 2.5);
      ctx.lineTo!(cx - 3, cy - 5.5);
      ctx.lineTo!(cx - 0.5, cy - 2.5);
    } else {
      ctx.moveTo!(cx - 5.5, cy + 2.5);
      ctx.lineTo!(cx - 3, cy + 5.5);
      ctx.lineTo!(cx - 0.5, cy + 2.5);
    }
    ctx.closePath!();
    ctx.fill!();
    ctx.beginPath!();
    ctx.moveTo!(cx + 0.5, cy - 1.5);
    ctx.lineTo!(cx + 5.5, cy - 1.5);
    ctx.lineTo!(cx + 3, cy + 2);
    ctx.closePath!();
    ctx.fill!();
  } else if (paths) {
    // The drop-down triangle (a 10 px drawing: M2 3.5h6L5 7z).
    ctx.fillStyle = ink;
    ctx.beginPath!();
    ctx.moveTo!(cx - 3, cy - 1.5);
    ctx.lineTo!(cx + 3, cy - 1.5);
    ctx.lineTo!(cx, cy + 2);
    ctx.closePath!();
    ctx.fill!();
  }
  if (clipped) ctx.restore!();
}

/**
 * Draw a `RangeLayout` onto a canvas context.  PURE in the sense that all
 * geometry is pre-computed; only the 2D API calls live here.
 *
 * Exported so unit-tests can supply a mock `CanvasCtx2D` and assert on the
 * draw calls via a spy/stub pattern.
 */
export function drawLayoutToCtx(
  layout: RangeLayout,
  ctx: CanvasCtx2D,
  /** The layout's cell pictures, decoded ({@link loadLayoutPictures}). */
  pictures?: ReadonlyMap<string, LoadedCellPicture>,
): void {
  const { canvasWidth, canvasHeight, cells } = layout;
  const padX =
    typeof layout.cellPaddingX === "number" && Number.isFinite(layout.cellPaddingX) && layout.cellPaddingX >= 0
      ? layout.cellPaddingX
      : EXPORT_CELL_PADDING_X;
  const canClip = Boolean(ctx.save && ctx.restore && ctx.beginPath && ctx.rect && ctx.clip);

  // White background for the whole export area.
  ctx.fillStyle = "#ffffff";
  ctx.fillRect(0, 0, canvasWidth, canvasHeight);

  // Cell backgrounds, pictures and check boxes first, every cell's: a text
  // that runs over the empty cells beside it is drawn over their fill.
  for (const cell of cells) {
    // Background (only when non-null / non-white); an angled band's fill is
    // the slanted band in place of the cell's rectangle.
    if (cell.band) {
      if (cell.band.fill && ctx.beginPath && ctx.moveTo && ctx.lineTo && ctx.closePath && ctx.fill) {
        ctx.fillStyle = cell.band.fill;
        ctx.beginPath();
        cell.band.shape.corners.forEach(([x, y], index) =>
          index === 0 ? ctx.moveTo!(cell.x + x, cell.y + y) : ctx.lineTo!(cell.x + x, cell.y + y));
        ctx.closePath();
        ctx.fill();
      }
    } else if (cell.backgroundColor && cell.backgroundColor !== "#ffffff") {
      ctx.fillStyle = cell.backgroundColor;
      ctx.fillRect(cell.x, cell.y, cell.width, cell.height);
    }
    // A data bar and a sparkline lie under the text, the icon beside it.
    if (cell.dataBar) drawDataBar(ctx, cell, cell.dataBar);
    if (cell.sparkline) drawSparkline(ctx, cell, cell.sparkline);
    if (cell.icon) drawCellIcon(ctx, cell, cell.icon);

    // A picture value, fitted in the cell as the grid shows it.
    const loaded = cell.picture ? pictures?.get(cell.picture.src) : undefined;
    if (cell.picture && loaded && ctx.drawImage) {
      const box = fitCellPicture(cell, loaded, cell.picture.position);
      if (box) ctx.drawImage(loaded.image, box.x, box.y, box.width, box.height);
    }
    if (cell.checkbox) drawCellCheckbox(ctx, cell, cell.checkbox.checked);
  }

  // The vertical gridlines a text runs over are not drawn (Excel): the
  // boundaries, by x and the cell's top, inside the extent each text covers.
  const gridlineCovered = new Set<string>();
  const boundaryKey = (x: number, y: number) => `${Math.round(x * 100)}:${Math.round(y * 100)}`;
  const boundaries = new Map<number, number[]>();
  for (const cell of cells) {
    const row = boundaries.get(cell.y) ?? [];
    row.push(cell.x, cell.x + cell.width);
    boundaries.set(cell.y, row);
  }
  const coverBoundaries = (cell: CellLayout, from: number, to: number) => {
    for (const x of boundaries.get(cell.y) ?? []) {
      if (x > from + 0.5 && x < to - 0.5) gridlineCovered.add(boundaryKey(x, cell.y));
    }
  };
  const textMeasure = (cell: CellLayout): number => {
    if (cell.runs) {
      return cell.runs.reduce((sum, run) => sum + runWidth(ctx, run), 0);
    }
    const drawSize = cell.script ? cell.fontSize * SPREADSHEET_SCRIPT_FONT_SCALE : cell.fontSize;
    ctx.font = [cell.italic ? "italic" : "", cell.bold ? "bold" : "", `${drawSize}px`, cell.fontFamily].filter(Boolean).join(" ");
    return ctx.measureText ? ctx.measureText(cell.text).width : cell.text.length * drawSize * 0.6;
  };

  // Text.
  for (const laid of cells) {
    if (!laid.text) continue;
    if (laid.rotation || laid.stacked) {
      // Kept in the cell, or along its band (which may lean past it).
      if (canClip) {
        ctx.save!();
        ctx.beginPath!();
        if (laid.band && ctx.moveTo && ctx.lineTo && ctx.closePath) {
          laid.band.shape.corners.forEach(([x, y], index) =>
            index === 0 ? ctx.moveTo!(laid.x + x, laid.y + y) : ctx.lineTo!(laid.x + x, laid.y + y));
          ctx.closePath();
        } else {
          ctx.rect!(laid.x, laid.y, laid.width, laid.height);
        }
        ctx.clip!();
      }
      drawOrientedText(ctx, laid, padX);
      if (canClip) ctx.restore!();
      continue;
    }
    // Shrink to Fit draws the text at the size it fits at.
    const cell = laid.shrink ? shrunkCell(ctx, laid, padX) : laid;
    // The text's box: the cell less its padding, its indent on the side it
    // counts from and an icon's room.
    const insetLeft = padX + (cell.indentLeft ?? 0);
    const insetRight = padX + (cell.indentRight ?? 0);
    // The extent the text may take: the cell, and the empty cells beside it
    // its alignment runs it over, as far as it reaches.
    let clipLeft = cell.x;
    let clipRight = cell.x + cell.width;
    if (cell.overflow) {
      const excess = textMeasure(cell) - Math.max(1, cell.width - insetLeft - insetRight);
      if (excess > 0) {
        const anchor = cell.textAlign;
        const leftward = anchor === "right" ? excess : anchor === "center" ? excess / 2 : 0;
        const rightward = anchor === "left" ? excess : anchor === "center" ? excess / 2 : 0;
        clipLeft = cell.x - Math.min(cell.overflow.left, leftward);
        clipRight = cell.x + cell.width + Math.min(cell.overflow.right, rightward);
        coverBoundaries(cell, clipLeft, clipRight);
      }
    }

    // Text, in the cell's own base direction (B397), kept inside its extent
    // as the grid keeps it: a line taller than its row is cut at the edges.
    const clipped = canClip;
    if (clipped) {
      ctx.save!();
      ctx.beginPath!();
      ctx.rect!(clipLeft, cell.y, clipRight - clipLeft, cell.height);
      ctx.clip!();
    }
    const previousDirection = ctx.direction;
    if (cell.direction && cell.text) ctx.direction = cell.direction;
    if (cell.text && cell.runs) {
      drawRichText(ctx, cell, cell.runs, { left: insetLeft, right: insetRight });
    } else if (cell.text) {
      // A whole-cell script is drawn smaller, raised or lowered (B399).
      const drawSize = cell.script ? cell.fontSize * SPREADSHEET_SCRIPT_FONT_SCALE : cell.fontSize;
      const shift = cell.script ? scriptBaselineShiftPx(cell.script, cell.fontSize) : 0;
      const fontParts: string[] = [];
      if (cell.italic) fontParts.push("italic");
      if (cell.bold) fontParts.push("bold");
      fontParts.push(`${drawSize}px`);
      fontParts.push(cell.fontFamily);

      ctx.font = fontParts.join(" ");
      ctx.fillStyle = cell.textColor;
      ctx.textBaseline = "middle";
      // Fill runs its copies from the cell's left edge (B398).
      const textAlign = cell.fill ? "left" : cell.textAlign;
      ctx.textAlign = textAlign as CanvasTextAlign;

      const textX =
        textAlign === "right"
          ? cell.x + cell.width - insetRight
          : textAlign === "center"
            ? cell.x + (insetLeft + cell.width - insetRight) / 2
            : cell.x + insetLeft;
      const maxWidth = Math.max(1, cell.width - insetLeft - insetRight);
      const measure = (text: string) =>
        ctx.measureText ? ctx.measureText(text).width : text.length * drawSize * 0.6;
      // A hard line break stays a line break in the picture, and a wrapped
      // cell breaks at its width (live audit B280); the lines stack at the
      // grid's pitch, the block at the cell's top, middle or bottom.
      const hardLines = cell.lines.length ? cell.lines : [cell.text];
      // Justify / Distributed wrap like Wrap Text (XA): their lines are
      // spread across the cell below.
      const spread = cell.horizontalSpread;
      const spreadIndent = spread === "distributed" ? Math.min(cell.spreadIndent ?? 0, maxWidth / 3) : 0;
      const spreadWidth = Math.max(1, maxWidth - spreadIndent * 2);
      const paragraphEnds = new Set<number>();
      const lines = cell.fill && hardLines.length === 1
        ? [horizontalFillText(cell.text, measure(cell.text), maxWidth)]
        : cell.wrapText || spread
          ? hardLines.flatMap((line) => {
              const wrapped = wrapLine(ctx, line, spread ? spreadWidth : maxWidth);
              return wrapped;
            })
          : hardLines;
      if (spread) {
        let at = -1;
        for (const line of hardLines) {
          at += wrapLine(ctx, line, spreadWidth).length;
          paragraphEnds.add(at);
        }
      }
      const lineHeight = cell.fontSize * SPREADSHEET_WRAP_LINE_HEIGHT;
      const lineCount = lines.length;
      // Vertical Justify / Distributed spread the lines over the cell's
      // height; otherwise the block stands by the vertical alignment.
      const lineY = (index: number): number => {
        const top = cell.y + EXPORT_CELL_PADDING_Y;
        const usable = Math.max(lineHeight, cell.height - EXPORT_CELL_PADDING_Y * 2);
        if (cell.verticalSpread === "justify") {
          if (lineCount === 1) return top + lineHeight / 2;
          return top + lineHeight / 2 + (index * (usable - lineHeight)) / (lineCount - 1);
        }
        if (cell.verticalSpread === "distributed") {
          const gap = Math.max(0, (usable - lineCount * lineHeight) / (lineCount + 1));
          return top + gap * (index + 1) + lineHeight * index + lineHeight / 2;
        }
        return firstLineMiddle(cell, lineCount, lineHeight) + index * lineHeight;
      };
      const firstY = lineY(0);
      lines.forEach((line, index) => {
        const stretch =
          spread === "distributed" ||
          (spread === "justify" && (!paragraphEnds.has(index) || cell.justifyLastLine));
        if (spread && stretch && line.trim() !== "") {
          drawSpreadLine(
            ctx,
            line,
            cell.x + insetLeft + spreadIndent,
            spreadWidth,
            lineY(index) + shift,
            spread === "distributed",
            measure,
          );
          return;
        }
        if (cell.numberLayout && lines.length === 1) {
          drawNumberLayoutLine(ctx, cell.numberLayout, cell.x + insetLeft, cell.x + cell.width - insetRight, lineY(index) + shift, measure);
          ctx.textAlign = textAlign as CanvasTextAlign;
          return;
        }
        // A text that may run over its neighbours is never condensed: it is
        // cut where they end (Excel), as are a number and a shrunk text
        // (fitted to the cell, cut at its smallest); a wrapped one keeps the
        // cell's width.
        if (cell.overflow || cell.shrink || cell.numeric) ctx.fillText(line, textX, lineY(index) + shift);
        else ctx.fillText(line, textX, lineY(index) + shift, maxWidth);
      });
      drawCellUnderline(
        ctx,
        cell,
        lines.map((line, index) => {
          const width = cell.overflow ? Math.min(measure(line), clipRight - clipLeft) : Math.min(measure(line), maxWidth);
          return {
            x: textAlign === "right" ? textX - width : textAlign === "center" ? textX - width / 2 : textX,
            y: firstY + index * lineHeight,
            width,
          };
        }),
        cell.fontSize,
      );
    }
    if (cell.direction && cell.text) ctx.direction = previousDirection ?? "inherit";
    if (cell.text && cell.phonetic) drawPhoneticGuide(ctx, cell, cell.phonetic, padX);
    if (clipped) ctx.restore!();
  }

  // Gridlines (drawn last so they appear over backgrounds).
  ctx.strokeStyle = EXPORT_GRID_LINE_COLOR;
  ctx.lineWidth = 0.5;
  for (const cell of cells) {
    const leftOpen = gridlineCovered.has(boundaryKey(cell.x, cell.y));
    const rightOpen = gridlineCovered.has(boundaryKey(cell.x + cell.width, cell.y));
    if ((!leftOpen && !rightOpen) || !ctx.beginPath || !ctx.moveTo || !ctx.lineTo || !ctx.stroke) {
      ctx.strokeRect(cell.x + 0.5, cell.y + 0.5, cell.width - 1, cell.height - 1);
      continue;
    }
    const x0 = cell.x + 0.5;
    const x1 = cell.x + cell.width - 0.5;
    const y0 = cell.y + 0.5;
    const y1 = cell.y + cell.height - 0.5;
    ctx.beginPath!();
    ctx.moveTo!(x0, y0);
    ctx.lineTo!(x1, y0);
    ctx.moveTo!(x0, y1);
    ctx.lineTo!(x1, y1);
    if (!leftOpen) {
      ctx.moveTo!(x0, y0);
      ctx.lineTo!(x0, y1);
    }
    if (!rightOpen) {
      ctx.moveTo!(x1, y0);
      ctx.lineTo!(x1, y1);
    }
    ctx.stroke!();
  }

  // The cells' own borders, over the gridlines, as bands along each edge: a
  // double edge is two bands with a gap (live audit B297).
  const band = (edge: BorderEdgeLine, x: number, y: number, w: number, h: number) => {
    ctx.fillStyle = edge.color;
    if (edge.double && edge.width >= 3) {
      const thin = Math.max(1, Math.floor(edge.width / 3));
      if (w >= h) {
        ctx.fillRect(x, y, w, thin);
        ctx.fillRect(x, y + h - thin, w, thin);
      } else {
        ctx.fillRect(x, y, thin, h);
        ctx.fillRect(x + w - thin, y, thin, h);
      }
      return;
    }
    ctx.fillRect(x, y, w, h);
  };
  for (const cell of cells) {
    if (cell.band) {
      // The band's edges, slanted, in place of the cell's own.
      if (ctx.beginPath && ctx.moveTo && ctx.lineTo && ctx.stroke) {
        for (const stroke of cell.band.strokes) {
          ctx.strokeStyle = stroke.color;
          ctx.lineWidth = stroke.width;
          ctx.setLineDash?.(stroke.dash ? stroke.dash.split(/\s+/).map(Number) : []);
          ctx.beginPath();
          ctx.moveTo(cell.x + stroke.x1, cell.y + stroke.y1);
          ctx.lineTo(cell.x + stroke.x2, cell.y + stroke.y2);
          ctx.stroke();
        }
        ctx.setLineDash?.([]);
      }
      continue;
    }
    const { top, right, bottom, left } = cell.borders;
    if (top) band(top, cell.x, cell.y, cell.width, top.width);
    if (bottom) band(bottom, cell.x, cell.y + cell.height - bottom.width, cell.width, bottom.width);
    if (left) band(left, cell.x, cell.y, left.width, cell.height);
    if (right) band(right, cell.x + cell.width - right.width, cell.y, right.width, cell.height);
  }

  // Header filter buttons, over the cells' text and borders (the window's
  // button stands over them).
  for (const cell of cells) {
    if (cell.filterButton) drawFilterButton(ctx, cell, cell.filterButton, Boolean(cell.filterButtonAtLeft));
  }

  // The drawings over the range, on top of the cells, bottom first; the
  // canvas's edges cut a drawing that runs past the range.
  for (const drawing of layout.drawings ?? []) {
    const loaded = pictures?.get(drawing.src);
    if (loaded && ctx.drawImage) {
      ctx.drawImage(loaded.image, drawing.x, drawing.y, drawing.width, drawing.height);
    }
  }
}

// ---------------------------------------------------------------------------
// Browser-level export functions
// ---------------------------------------------------------------------------

/**
 * Raster a detached range layout into a PNG data URL for Excel's Paste as
 * Picture command. Unlike download/copy sinks this is synchronous, allowing
 * the caller to validate the complete image object before its one worksheet
 * mutation. Every browser/canvas failure is fail-closed, including tainted
 * canvases and oversized data URLs rejected by the sheet-image model.
 */
/**
 * A short digest of everything a layout draws (its cells' text, runs, fills, borders, sizes, pictures' sources):
 * two layouts with the same digest are the same picture. Objects other than plain ones and arrays are read as their
 * text (an image element as its source).
 */
export function rangeLayoutFingerprint(layout: RangeLayout): string {
  let text: string;
  try {
    text = JSON.stringify(layout, (_key, value: unknown) => {
      if (value === null || typeof value !== "object" || Array.isArray(value)) return value;
      const proto = Object.getPrototypeOf(value);
      if (proto === Object.prototype || proto === null) return value;
      const source = (value as { src?: unknown }).src;
      return typeof source === "string" ? source : String(value);
    });
  } catch {
    return "";
  }
  let hash = 2166136261;
  for (let index = 0; index < text.length; index++) { hash ^= text.charCodeAt(index); hash = Math.imul(hash, 16777619); }
  return `L${(hash >>> 0).toString(36)}.${text.length}`;
}

export function rangeLayoutToPngDataUrl(
  layout: RangeLayout,
  scale = 2,
): string | null {
  if (
    typeof document === "undefined" ||
    typeof document.createElement !== "function" ||
    !Number.isFinite(layout.canvasWidth) ||
    !Number.isFinite(layout.canvasHeight) ||
    layout.canvasWidth <= 0 ||
    layout.canvasHeight <= 0 ||
    !Number.isFinite(scale) ||
    scale < 1 ||
    scale > 4
  ) {
    return null;
  }

  const pixelWidth = Math.round(layout.canvasWidth * scale);
  const pixelHeight = Math.round(layout.canvasHeight * scale);
  if (
    !Number.isSafeInteger(pixelWidth) ||
    !Number.isSafeInteger(pixelHeight) ||
    pixelWidth < 1 ||
    pixelHeight < 1 ||
    pixelWidth > MAX_RANGE_PICTURE_CANVAS_EDGE ||
    pixelHeight > MAX_RANGE_PICTURE_CANVAS_EDGE ||
    pixelWidth * pixelHeight > MAX_RANGE_PICTURE_CANVAS_PIXELS
  ) {
    return null;
  }

  try {
    const canvas = document.createElement("canvas");
    canvas.width = pixelWidth;
    canvas.height = pixelHeight;
    const ctx = canvas.getContext("2d");
    if (!ctx || typeof canvas.toDataURL !== "function") return null;
    ctx.scale(scale, scale);
    drawLayoutToCtx(layout, ctx);
    const dataUrl = canvas.toDataURL("image/png");
    if (
      typeof dataUrl !== "string" ||
      dataUrl.length > MAX_IMAGE_SRC_LENGTH ||
      dataUrl.slice(0, 22).toLowerCase() !== "data:image/png;base64,"
    ) {
      return null;
    }
    return dataUrl;
  } catch {
    return null;
  }
}

/**
 * Raster the pre-computed layout to a PNG and trigger a download.
 * BROWSER-ONLY — `document.createElement("canvas")` must be available.
 * Returns `true` when a download was triggered, `false` on capability failure.
 *
 * @param layout  Output of {@link computeRangeLayout}.
 * @param label   Human-readable label for the filename (sanitized).
 * @param scale   Device-pixel multiplier (default 2 for crisp high-DPI PNG).
 */
export async function downloadRangeLayout(
  layout: RangeLayout,
  label: string,
  scale = 2,
): Promise<boolean> {
  if (
    typeof document === "undefined" ||
    typeof document.createElement !== "function"
  ) {
    return false;
  }
  const { canvasWidth, canvasHeight } = layout;
  const pictures = await loadLayoutPictures(layout);
  if (!pictures) return false;
  const s = Math.max(1, Math.min(4, scale));
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(canvasWidth * s));
  canvas.height = Math.max(1, Math.round(canvasHeight * s));
  const ctx = canvas.getContext("2d");
  if (!ctx) return false;

  ctx.scale(s, s);
  drawLayoutToCtx(layout, ctx, pictures);

  return new Promise<boolean>((resolve) => {
    if (typeof canvas.toBlob !== "function") {
      resolve(false);
      return;
    }
    canvas.toBlob((blob) => {
      if (!blob) {
        resolve(false);
        return;
      }
      resolve(_downloadPngBlob(_toPngFilename(label, "spreadsheet"), blob));
    }, "image/png");
  });
}

/**
 * Serialize a chart `<svg>` to a data URL and raster + download as PNG.
 * Delegates to the shared `lib/export/svg-to-png` pipeline via a dynamic
 * import so this module has zero static dependency on it (keeps it
 * unit-testable in isolation and avoids the file-not-found error if the file
 * doesn't exist on the current checkout).
 *
 * @param svgEl   The `<svg>` rendered by MiniChart (live DOM element).
 * @param label   Human-readable chart label for the filename.
 * @param opts    Optional width/height/scale/background overrides.
 */
export async function exportChartSvgToPng(
  svgEl: SVGSVGElement,
  label: string,
  opts: SvgToPngOptions = {},
): Promise<boolean> {
  // Dynamic import so tests that don't exercise this path are unaffected.
  const { exportSvgElementToPng } = await import("@mrnote/core/web/lib/export/svg-to-png.ts");
  return exportSvgElementToPng(svgEl, label, {
    scale: 2,
    background: "#ffffff",
    ...opts,
  });
}

/**
 * One line of a number format that fills: the parts before the fill from the
 * left edge, the parts after it ending at the right edge, and the fill
 * character repeated as many whole times as fit between them (a space fill
 * is just the gap). A reserve (`_x`) holds x's width and draws nothing.
 */
function drawNumberLayoutLine(
  ctx: CanvasCtx2D,
  parts: readonly NumberFormatLayoutPart[],
  left: number,
  right: number,
  y: number,
  measure: (text: string) => number,
): void {
  const fillIndex = parts.findIndex((part) => part.kind === "fill");
  const widthOf = (part: NumberFormatLayoutPart) => measure(part.kind === "text" ? part.text : part.character);
  ctx.textAlign = "left";
  let x = left;
  for (const part of parts.slice(0, fillIndex)) {
    if (part.kind === "text" && part.text) ctx.fillText(part.text, x, y);
    x += widthOf(part);
  }
  let end = right;
  for (const part of parts.slice(fillIndex + 1).reverse()) {
    end -= widthOf(part);
    if (part.kind === "text" && part.text) ctx.fillText(part.text, end, y);
  }
  const fill = parts[fillIndex];
  if (fill?.kind === "fill" && fill.character.trim()) {
    const glyph = measure(fill.character);
    const count = glyph > 0 ? Math.max(0, Math.floor((end - x + 1e-7) / glyph)) : 0;
    if (count > 0) ctx.fillText(fill.character.repeat(count), x, y);
  }
}

/**
 * Convenience: given a pre-built `ExportCell` map and range bounds, compute the
 * layout + download as PNG.  This is what SpreadsheetWindow calls.
 */
export async function exportRangeToPng(
  params: RangeLayoutInput,
  label: string,
): Promise<boolean> {
  const layout = computeRangeLayout(params);
  return downloadRangeLayout(layout, label);
}

/**
 * Copy the range to the SYSTEM CLIPBOARD as a PNG (Excel Home ▸ Copy ▸
 * Copy as Picture). Same layout + draw as the download path; only the sink
 * differs. Returns false where the async Clipboard API is unavailable
 * (insecure context, or a browser without ClipboardItem) — the caller
 * surfaces that as a toast rather than failing silently.
 *
 * `drawings` are the drawings over the range while they are still being
 * rendered: the clipboard write starts at once, inside the click that asked
 * for it (the permission to write lasts only a moment), and the picture is
 * drawn when they are ready. Null fails the copy rather than leaving them
 * out.
 */
export async function copyRangeAsPictureToClipboard(
  params: RangeLayoutInput,
  options: {
    drawings?: Promise<ReadonlyArray<RangePictureDrawing> | null>;
    scale?: number;
  } = {},
): Promise<boolean> {
  if (
    typeof document === "undefined" ||
    typeof navigator === "undefined" ||
    !navigator.clipboard ||
    typeof ClipboardItem === "undefined"
  ) {
    return false;
  }
  const s = Math.max(1, Math.min(4, options.scale ?? 2));
  const png = (async (): Promise<Blob> => {
    const drawings = options.drawings ? await options.drawings : params.drawings;
    if (options.drawings && !drawings) throw new Error("range picture drawings unavailable");
    const layout = computeRangeLayout(drawings ? { ...params, drawings } : params);
    // The cells' picture values and the drawings are decoded before anything
    // is drawn; one that cannot be is a failed copy, never a picture with a
    // hole or `#VALUE!`.
    const pictures = await loadLayoutPictures(layout);
    if (!pictures) throw new Error("range picture images unavailable");
    const canvas = document.createElement("canvas");
    canvas.width = Math.max(1, Math.round(layout.canvasWidth * s));
    canvas.height = Math.max(1, Math.round(layout.canvasHeight * s));
    const ctx = canvas.getContext("2d");
    if (!ctx || typeof canvas.toBlob !== "function") throw new Error("no canvas");
    ctx.scale(s, s);
    drawLayoutToCtx(layout, ctx, pictures);
    const blob = await new Promise<Blob | null>((resolve) => {
      canvas.toBlob((result) => resolve(result), "image/png");
    });
    if (!blob) throw new Error("range picture not encoded");
    return blob;
  })();
  // Its failure is read below; never reported as unhandled meanwhile.
  png.catch(() => undefined);
  try {
    await navigator.clipboard.write([new ClipboardItem({ "image/png": png })]);
    return true;
  } catch {
    // A browser that takes only a finished Blob gets the finished one.
    try {
      const blob = await png;
      await navigator.clipboard.write([new ClipboardItem({ "image/png": blob })]);
      return true;
    } catch {
      return false;
    }
  }
}

// ---------------------------------------------------------------------------
// Chart SVG discovery helper (browser-only, uses querySelector)
// ---------------------------------------------------------------------------

/**
 * Find the first `<svg>` inside the chart canvas container for the given chart
 * id (`data-chart-id` attribute on the wrapper div rendered by FloatingChart).
 *
 * Returns `null` when the container or SVG is not found.
 */
export function findChartSvg(chartId: string): SVGSVGElement | null {
  if (typeof document === "undefined") return null;
  const container = document.querySelector<HTMLElement>(
    `[data-chart-id="${CSS.escape(chartId)}"] [data-testid="spreadsheet-chart-canvas-${CSS.escape(chartId)}"]`,
  );
  if (!container) return null;
  return container.querySelector<SVGSVGElement>("svg");
}
