/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import OFFICE_APPLICATION_STANDARD_FONT_TABLE from "./office-application-standard-font.json";
import OFFICE_DIGIT_ADVANCES from "@mrnote/core/web/lib/spreadsheet/office-digit-advances.json";
import OFFICE_DIGIT_WHOLE_EM from "@mrnote/core/web/lib/spreadsheet/office-digit-whole-em.json";
import OFFICE_PRINT_METRICS from "./office-print-metrics.json";
import OFFICE_ROW_METRICS from "@mrnote/core/web/lib/spreadsheet/office-row-metrics.json";
import { officeDigitWidth, officeRowHeight } from "@mrnote/core/web/lib/spreadsheet/grid-sizing.ts";
import { excelWindowsFaceKey, type ExcelFontRecordClass } from "@mrnote/core/web/lib/office-fonts/excel-windows-faces.ts";





























export const OFFICE_PRINT_DPI = 600;
const DOTS_PER_SCREEN_PIXEL = OFFICE_PRINT_DPI / 96;

export interface OfficePrintScale {
  /** Printed width of a screen column pixel, in screen pixels. */
  readonly x: number;
  /** Printed height of a screen row pixel, in screen pixels. */
  readonly y: number;
}

export const OFFICE_PRINT_IDENTITY: OfficePrintScale = Object.freeze({ x: 1, y: 1 });

type MeasuredEntry = readonly [screenRowPx: number, printedRowDots: number, printedDigitDots: number];

/**
 * The Japanese MS faces print alike (one table, the server's
 * _OFFICE_MS_JAPANESE_PRINT_FACES): a face of them the table lacks a size for
 * reads its siblings' (R102-X10's Normal 明朝, drawn in ＭＳ Ｐ明朝 11: its
 * 15 px rows print 85 dots), and GDI's ASCII names read the Japanese ones.
 */
const MS_JAPANESE_PRINT_FACES = ["ｍｓ 明朝", "ｍｓ ｐ明朝", "ｍｓ ゴシック", "ｍｓ ｐゴシック"] as const;
const PRINT_FACE_ALIASES: Readonly<Record<string, string>> = {
  "ms mincho": "ｍｓ 明朝",
  "ms pmincho": "ｍｓ ｐ明朝",
  "ms gothic": "ｍｓ ゴシック",
  "ms pgothic": "ｍｓ ｐゴシック",
};

function measuredSizes(family: string): Readonly<Record<string, unknown>> | undefined {
  const table = OFFICE_PRINT_METRICS as unknown as Readonly<Record<string, unknown>>;
  const at = PRINT_FACE_ALIASES[family] ?? family;
  const own = table[at];
  const sizes = own && typeof own === "object" ? (own as Readonly<Record<string, unknown>>) : undefined;
  if (!(MS_JAPANESE_PRINT_FACES as readonly string[]).includes(at)) return sizes;
  const merged: Record<string, unknown> = {};
  for (const face of MS_JAPANESE_PRINT_FACES) {
    const sibling = table[face];
    if (face !== at && sibling && typeof sibling === "object") Object.assign(merged, sibling);
  }
  if (sizes) Object.assign(merged, sizes);
  return Object.keys(merged).length > 0 ? merged : undefined;
}

function measured(family: string, sizePt: number): MeasuredEntry | undefined {
  const sizes = measuredSizes(family);
  if (!sizes) return undefined;
  // The quarter point's own entry where the probes measured one (Microsoft Sans Serif 8.25, a .NET grid export's
  // Normal font, prints an 87-dot row and a 38-dot digit between 8 pt's and 8.5 pt's: lookwin lw199 p199,
  // R534-X32), else the half point's; the API's _office_print_size_entry.
  const entry = sizes[String(Math.round(sizePt * 4) / 4)] ?? sizes[String(Math.round(sizePt * 2) / 2)];
  return Array.isArray(entry) && entry.length === 3 && entry.every((value) => typeof value === "number" && value > 0)
    ? (entry as unknown as MeasuredEntry)
    : undefined;
}

/**
 * The printed default row of a face the probes did not measure, in printer
 * dots: the face's line box at the whole-dot em (as officeRowHeight builds
 * the screen row) plus 8 dots, what the measured faces carry above their line
 * box (6-10 dots for every face without a measured screen correction).
 */
function estimatedPrintedRowDots(family: string, sizePt: number): number {
  const metrics = OFFICE_ROW_METRICS as Readonly<Record<string, readonly number[]>>;
  const [ascent, descent, leading, unitsPerEm] = metrics[family] ?? metrics.calibri;
  const em = Math.ceil((sizePt * OFFICE_PRINT_DPI) / 72 - 1e-9);
  return (
    Math.ceil((ascent * em) / unitsPerEm) +
    Math.floor((2 * descent * em + unitsPerEm) / (2 * unitsPerEm)) +
    Math.floor((leading * em) / unitsPerEm) +
    8
  );
}

/** The printed maximum digit width of a face the probes did not measure, in
 * printer dots: the digit's advance at the whole-dot em (half the em for the
 * East Asian fixed-pitch faces), as officeDigitWidth counts it on screen. */
function estimatedPrintedDigitDots(family: string, sizePt: number): number {
  const em = Math.floor((sizePt * OFFICE_PRINT_DPI) / 72 + 0.5);
  if ((OFFICE_DIGIT_WHOLE_EM as readonly string[]).includes(family)) return Math.max(1, Math.floor(em / 2 + 0.5));
  const advances = OFFICE_DIGIT_ADVANCES as Readonly<Record<string, number>>;
  return Math.max(1, Math.round((advances[family] ?? advances.calibri) * em));
}

/**
 * How far Windows Excel sets a left- and a right-aligned printed line in from
 * its cell's edges, in printer dots on the paper: half the margin its printer
 * re-wraps in, m = round(digit / 2) + 7 (digit: the face's widest digit at the
 * printer's pixels per em at the page's `scale`), floor(m / 2) + 1 on the
 * left and ceil(m / 2) on the right (lookwin p141-lw: 8 faces at 8-48 pt, 100
 * and 70 %: Calibri 12 17 dots, 48 55, Arial Bold 36 46). The API's
 * draw_cell_text_upright inset_left / inset_right; `margin` is m itself, the
 * room a printed line re-wraps in being the printed column less it (the API's
 * cell_text_lines, lookwin p138-lw).
 */
export function officePrintedTextInsetDots(family: string, sizePt: number, scale = 1): { left: number; right: number; margin: number } | undefined {
  if (!(sizePt > 0) || !(scale > 0)) return undefined;
  const key = excelWindowsFaceKey(family, null);
  const em = (sizePt * scale * OFFICE_PRINT_DPI) / 72;
  const advances = OFFICE_DIGIT_ADVANCES as Readonly<Record<string, number>>;
  const digit = (OFFICE_DIGIT_WHOLE_EM as readonly string[]).includes(key)
    ? Math.max(1, Math.floor(Math.floor(em + 0.5) / 2 + 0.5))
    : Math.max(1, Math.round((advances[key] ?? advances.calibri ?? 0.50684) * em));
  const margin = Math.floor(digit / 2 + 0.5) + 7;
  return { left: Math.floor(margin / 2) + 1, right: margin - Math.floor(margin / 2), margin };
}

/**
 * Windows Excel's printed Shrink to Fit size, printer dots. Excel shrinks the
 * text as a zoom: the page's whole-percent scale times the fit (the room over
 * the text's width), taken down to a whole percent; the font at that zoom is
 * a whole number of twips, then of printer dots, never under two (lookwin
 * p118-lw shr3: MS PGothic and Arial 8-22 pt at 25 % print the same sizes and
 * skip the same ones -- 14 pt never 4/11/17/24 dots, 12 pt none; the API's
 * office_shrunk_printed_dots).
 */
export function officeShrunkPrintedDots(sizePt: number, scale: number, fit: number): number {
  const percent = Math.max(1, Math.floor(Math.max(1, Math.round(scale * 100)) * fit + 1e-9));
  const twips = Math.floor((sizePt * 20 * percent) / 100 + 0.5);
  return Math.max(2, Math.floor((twips * OFFICE_PRINT_DPI) / 1440 + 0.5));
}

/**
 * How Windows Excel's printer scales a workbook's grid: from its Normal font
 * (font 0, the native grid font) and the screen digit width its columns are
 * counted in (officeDigitWidth of that font unless given).
 */
/** East Asian faces a cell may name in Latin letters (office_cjk_latin_face's). */
const LATIN_NAMED_EAST_ASIAN_FACES = new Set(["ms gothic", "ms pgothic", "ms mincho", "ms pmincho", "meiryo", "meiryo ui",
  "yu gothic", "yu mincho", "simsun", "nsimsun", "simhei", "microsoft yahei", "dengxian", "pmingliu", "mingliu",
  "microsoft jhenghei", "malgun gothic", "gulim", "dotum", "batang", "gungsuh"]);

/**
 * A printed Western face's size, page px: Windows Excel prints it at a whole
 * number of printer pixels per em at the page's scale, its advances with it
 * (lookwin bench: Calibri 11 at 100% 92 dots, 11.04 pt; Times New Roman 18
 * at 35% 6.36 pt; the API's draw_cell_text_upright). `dotPx` is the page px
 * of one printer dot. An East Asian face keeps its size: its words keep the
 * unrounded size's widths (R356-X27).
 */
export function officePrintedFontPx(family: string, sizePx: number, dotPx: number): number {
  if (!(sizePx > 0) || !(dotPx > 0)) return sizePx;
  if (officeEastAsianFamily(family)) return sizePx;
  return Math.max(1, Math.floor(sizePx / dotPx + 0.5)) * dotPx;
}

/** An East Asian Office face, by a name in its own script or in Latin letters. */
export function officeEastAsianFamily(family: string): boolean {
  const name = family.trim();
  return [...name].some((character) => (character.codePointAt(0) ?? 0) >= 0x3000) || LATIN_NAMED_EAST_ASIAN_FACES.has(name.toLowerCase());
}

export function officePrintScale(
  font: { readonly family?: string; readonly sizePt?: number; readonly record?: ExcelFontRecordClass | null } | undefined,
  screenDigitWidth?: number,
  // The face the printer sets the grid in where that is not the screen's
  // (officeThemeFacePrintsInStandardFont), at the Normal font's size.
  printerFamily?: string,
): OfficePrintScale {
  const size = font?.sizePt;
  if (typeof size !== "number" || !Number.isFinite(size) || size <= 0 || size > 409) return OFFICE_PRINT_IDENTITY;
  // The face Windows Excel draws the Normal font in (a face it lacks prints as
  // Arial); a print measured under the name itself comes first (Osaka 12).
  const family = excelWindowsFaceKey(font?.family, font?.record);
  const entry = measured((font?.family ?? "").trim().toLowerCase(), size) ?? measured(family, size);
  const printer = printerFamily ? excelWindowsFaceKey(printerFamily) : undefined;
  const printerEntry = printerFamily && printer
    ? measured(printerFamily.trim().toLowerCase(), size) ?? measured(printer, size)
    : entry;
  const screenRow = entry?.[0] ?? officeRowHeight(font);
  const printedRow = printerEntry?.[1] ?? estimatedPrintedRowDots(printer ?? family, size);
  const screenDigit =
    typeof screenDigitWidth === "number" && Number.isFinite(screenDigitWidth) && screenDigitWidth > 0
      ? screenDigitWidth
      : officeDigitWidth(font);
  const printedDigit = printerEntry?.[2] ?? estimatedPrintedDigitDots(printer ?? family, size);
  if (!(screenRow > 0) || !(screenDigit > 0)) return OFFICE_PRINT_IDENTITY;
  return {
    x: printedDigit / (DOTS_PER_SCREEN_PIXEL * screenDigit),
    y: printedRow / (DOTS_PER_SCREEN_PIXEL * screenRow),
  };
}

/**
 * Whether Windows Excel prints a grid whose theme-bound Normal font a Western
 * UI draws in `face` (the theme slot's Latin face, put in place of the face
 * the record names: nativeGridFontForLocale) in the application's standard
 * font's printer metrics, at the Normal font's size: an Aptos face (Office's
 * cloud fonts) in place of an East Asian face (`recordFamily`, the name the
 * Normal font's record states; the files of the rule state an East Asian
 * charset with it). The screen grid keeps Aptos's pixels; the printer sets the rows
 * and columns in the standard font's dots (R507-X27 and R481-X19 游ゴシック 11
 * charset 128, R500-X15 等线 11 charset 134, minor over an Aptos Narrow theme:
 * their 20 px default rows print 113 dots, 宋体 11's, not Aptos Narrow's 127;
 * R496-X72's 12 pt ones 宋体 12's 122). A record that names Aptos Narrow
 * itself prints in Aptos Narrow (R501-X35, R502-X33, R504-X74), a Calibri
 * theme in Calibri (R507-X22); R503-X09's Arial (charset 177) prints
 * otherwise (its rows Arial's 114 dots) and is left as it was. The API's
 * office_theme_face_prints_in_standard_font.
 */
export function officeThemeFacePrintsInStandardFont(face: string | null | undefined, recordFamily: string | null | undefined): boolean {
  return typeof face === "string" && /^aptos(?:\s|$)/i.test(face.trim())
    && typeof recordFamily === "string" && officeEastAsianFamily(recordFamily);
}

/** The face GDI gives an East Asian charset's record whose face it cannot
 * use, by the script the record's name is in (excel-windows-faces.json's
 * substitutes by charset): Japanese MS PGothic, Korean Gulim, Traditional
 * Chinese PMingLiU, else Simplified Chinese SimSun. */
const EAST_ASIAN_NAME_CHARSET_FACES: readonly (readonly [RegExp, string])[] = [
  [/[\u3040-\u30ff]|游|^ms |^yu |^meiryo/i, "ＭＳ Ｐゴシック"],
  [/[\uac00-\ud7af]|^malgun|^gulim|^dotum|^batang|^gungsuh/i, "굴림"],
  [/[細體]|^pmingliu|^mingliu|jhenghei/i, "新細明體"],
];

/**
 * The face Windows Excel prints a cell's text in where its theme-bound
 * Normal font prints in the application's standard font's metrics
 * (officeThemeFacePrintsInStandardFont): the face GDI gives the record's East
 * Asian charset, not the Aptos face (R500-X15's 等线 charset 134 cells print
 * in SimSun, R481-X19's 游ゴシック 128 in MS PGothic, Excel's PDFs). Undefined
 * for a name that is not East Asian. The API's office_theme_face_printed_family.
 */
export function officeThemeFacePrintedFamily(recordFamily: string | null | undefined): string | undefined {
  const name = (recordFamily ?? "").trim();
  if (!name || !officeEastAsianFamily(name)) return undefined;
  return EAST_ASIAN_NAME_CHARSET_FACES.find(([pattern]) => pattern.test(name))?.[1] ?? "宋体";
}

/**
 * The grid font a print draws where its theme face is one Windows Excel's
 * printer cannot use (officeThemeFacePrintsInStandardFont): `drawn` (the
 * face the UI draws, nativeGridFontForLocale) with the record's printed face
 * (officeThemeFacePrintedFamily) as its family AND as the face of its theme
 * slot, since a styled cell bound to that slot takes the slot's face
 * (cellStyleCss: bodyFamily / headingFamily) -- R500-X15's cells all carry
 * the sheet's default alignment and printed in Aptos Narrow with only the
 * family replaced. `drawn` itself otherwise.
 */
export function officeThemeFacePrintedGridFont<
  F extends { family: string; themeRole?: "major" | "minor"; bodyFamily?: string; headingFamily?: string },
>(drawn: F, recordFamily: string): F {
  if (drawn.family === recordFamily || !officeThemeFacePrintsInStandardFont(drawn.family, recordFamily)) return drawn;
  const printed = officeThemeFacePrintedFamily(recordFamily);
  if (!printed) return drawn;
  return { ...drawn, family: printed, ...(drawn.themeRole === "major" ? { headingFamily: printed } : { bodyFamily: printed }) };
}

/**
 * The application's standard font (office-application-standard-font.json, the
 * API's office_application_standard_font): 宋体 11 as the zh-CN Windows Excel
 * the prints are measured on has it; an en-US Excel's is unproven. The one
 * place that names it.
 */
export const OFFICE_APPLICATION_STANDARD_FONT: { readonly family: string; readonly sizePt: number } = Object.freeze({
  family: OFFICE_APPLICATION_STANDARD_FONT_TABLE.family,
  sizePt: OFFICE_APPLICATION_STANDARD_FONT_TABLE.sizePt,
});

/**
 * The printer's scale of a grid laid out in the application's standard font,
 * in place of officePrintScale of the workbook's Normal font: 宋体 11's
 * 46 / (6.25 x 8) and 113 / (6.25 x 18). The screen grid keeps the workbook's
 * own pixels; only the print takes this scale. The API's
 * office_application_standard_print_scale.
 */
export function officeApplicationStandardPrintScale(): OfficePrintScale {
  return officePrintScale(OFFICE_APPLICATION_STANDARD_FONT);
}

/** The printSettings fields only a worksheet's own <pageSetup> element gives
 * (the API's _PAGE_SETUP_PRINT_FIELDS). */
const PAGE_SETUP_PRINT_FIELDS = ["orientation", "paperSize", "paperSizeNativeId", "printerResolution", "printerSettingsPart",
  "pageOrder", "blackAndWhite", "draft", "printCellComments", "printErrorsAs", "firstPageNumber", "copies", "scaling"] as const;

/**
 * Whether Windows Excel's File > Print lays `sheet`'s grid out in the
 * application's standard font's metrics (officeApplicationStandardPrintScale)
 * instead of the workbook's Normal font's: a worksheet that states no
 * <pageSetup>, in a workbook that holds a chart sheet, hidden or not (lookwin
 * p192-lw; R452-X03's first sheet, 3 column bands where the Normal font's
 * scale gave 4). A worksheet with any <pageSetup> prints as ever, and so does
 * every worksheet of a workbook whose charts all stand on worksheets. The
 * API's office_prints_in_application_standard_font with print_route.
 */
export function officePrintsInApplicationStandardFont(
  sheet: { readonly chartSheet?: unknown; readonly printSettings?: unknown } | undefined,
  sheets: readonly { readonly chartSheet?: unknown }[] | undefined,
): boolean {
  if (!sheet || sheet.chartSheet === true || !sheets) return false;
  const settings = sheet.printSettings;
  if (settings && typeof settings === "object") {
    const stated = settings as Readonly<Record<string, unknown>>;
    if (PAGE_SETUP_PRINT_FIELDS.some((field) => stated[field] !== undefined && stated[field] !== null)) return false;
  }
  return sheets.some((other) => other.chartSheet === true);
}

/**
 * How Save as PDF lays out a worksheet File > Print lays out in the
 * application's standard font (officePrintsInApplicationStandardFont): "draw"
 * -- in those metrics, pages and all -- only the worksheet that is both the
 * first sheet shown and the workbook's active one (lookwin p192-lw c01-c04,
 * c26-c31; R439-X08: its Data sheet alone); "pageBreaks" for every other: drawn
 * at its own Normal font's scale, its pages broken where File > Print breaks
 * them (R452-X04: 53 rows a page 12.36 pt apart where the Normal font fits
 * 55; R505-X03's Sheet2, A..I printed 49 pt columns, past the right margin);
 * false for a worksheet File > Print draws as ever. `activeSheetId`: the
 * sheet the workbook opens on. The API's office_prints_in_application_standard_font
 * with print_route false and its _pageBreakScale.
 */
export function officeSaveAsPdfApplicationStandardFont(
  sheet: { readonly id?: unknown; readonly chartSheet?: unknown; readonly printSettings?: unknown } | undefined,
  sheets: readonly { readonly id?: unknown; readonly chartSheet?: unknown; readonly hidden?: unknown; readonly sheetState?: unknown }[] | undefined,
  activeSheetId: unknown,
): "draw" | "pageBreaks" | false {
  if (!officePrintsInApplicationStandardFont(sheet, sheets) || !sheet || !sheets) return false;
  const firstShown = sheets.find((other) => other.hidden !== true && other.sheetState !== "hidden" && other.sheetState !== "veryHidden");
  return sheet.id !== undefined && firstShown?.id === sheet.id && activeSheetId === sheet.id ? "draw" : "pageBreaks";
}

/**
 * One line of a face as Windows Excel's printer sets it, in 600-dpi dots: the
 * face's printed default row (office-print-metrics.json), a size the table
 * lacks read off the face's measured sizes where it has three or more (a
 * straight line through them: Aptos Narrow 6-12 pt give 202 dots at 18 pt,
 * lookwin p107-lw prints 201), else the estimate. Wrapped lines print this
 * far apart whatever the sheet's Normal font (p107-lw: Calibri 11 lines 121
 * dots apart in an Aptos Narrow 11 sheet). The API's office_printed_row_dots.
 */
export function officePrintedRowDots(
  font: { readonly family?: string; readonly sizePt?: number; readonly record?: ExcelFontRecordClass | null },
): number | undefined {
  const size = font.sizePt;
  if (typeof size !== "number" || !Number.isFinite(size) || size <= 0 || size > 409) return undefined;
  const family = excelWindowsFaceKey(font.family, font.record);
  for (const at of [(font.family ?? "").trim().toLowerCase(), family]) {
    if (!at || at.startsWith("_")) continue;
    const entry = measured(at, size);
    if (entry) return entry[1];
    const sizes = measuredSizes(at);
    if (!sizes || typeof sizes !== "object") continue;
    const points: [number, number][] = [];
    for (const [key, value] of Object.entries(sizes as Readonly<Record<string, unknown>>)) {
      if (Array.isArray(value) && value.length === 3 && typeof value[1] === "number") points.push([Number(key), value[1]]);
    }
    if (points.length < 3) continue;
    const meanX = points.reduce((total, [x]) => total + x, 0) / points.length;
    const meanY = points.reduce((total, [, y]) => total + y, 0) / points.length;
    const spread = points.reduce((total, [x]) => total + (x - meanX) ** 2, 0);
    if (!(spread > 0)) continue;
    const slope = points.reduce((total, [x, y]) => total + (x - meanX) * (y - meanY), 0) / spread;
    return Math.max(1, Math.floor(meanY + slope * (size - meanX) + 0.5));
  }
  return estimatedPrintedRowDots(family, size);
}

/** The anchor a drawing prints by: Windows Excel prints an object the file
 * places by two cell markers (`fileMarkers`, an `xdr:twoCellAnchor` of any
 * `editAs`), or that the export writes so (`editAs` equal to its kind), by
 * those markers in the printed grid, as a two-cell anchor (lookwin p75-lw,
 * p78-lw; the API's drawing_rotation_box.marker_print_anchor). */
export function officePrintAnchorKind(
  anchor: { readonly kind?: string; readonly fileMarkers?: unknown; readonly editAs?: unknown } | undefined,
): "twoCell" | "oneCell" | "absolute" {
  const kind = anchor?.kind === "oneCell" || anchor?.kind === "absolute" ? anchor.kind : "twoCell";
  if (kind !== "twoCell" && (anchor?.fileMarkers === true || anchor?.editAs === kind)) return "twoCell";
  return kind;
}

/** The size a one-cell drawing the file places by two cell markers spans on
 * the grid the page lays out (`layout*`, hidden lines 0), in that grid's px.
 * Its extent is the one its markers span on the sheet's own grid (`file*`:
 * the widths and heights the workbook states, as the import measured
 * `widthEmu` / `heightEmu`, the API's drawing_rotation_box._axes); Windows
 * Excel keeps the far marker, a line and an offset in it (never past the
 * line's end), wherever its own grid puts the lines -- R453-X59's pictures
 * over default 20 pt rows Windows Excel fits at 21 px printed 7.93 rows tall
 * (124 pt), where the extent stood on the fitted rows printed 10.1 (157.5 pt).
 * The near marker is the anchor's own. Null for any other anchor. */
export function officeMarkedDrawingSize(
  anchor: {
    readonly kind?: string;
    readonly fileMarkers?: unknown;
    readonly editAs?: unknown;
    readonly from?: { readonly row?: unknown; readonly column?: unknown; readonly col?: unknown;
      readonly rowOffset?: unknown; readonly columnOffset?: unknown; readonly colOffset?: unknown };
    readonly widthEmu?: unknown;
    readonly heightEmu?: unknown;
  } | undefined,
  file: { readonly columnWidth: (column: number) => number; readonly rowHeight: (row: number) => number },
  layout: { readonly columnWidth: (column: number) => number; readonly rowHeight: (row: number) => number },
): { width: number; height: number } | null {
  if (anchor?.kind !== "oneCell" || !(anchor.fileMarkers === true || anchor.editAs === "oneCell") || !anchor.from) return null;
  const emu = (value: unknown) => typeof value === "number" && Number.isFinite(value) ? value : Number.NaN;
  const width = emu(anchor.widthEmu) / 9525, height = emu(anchor.heightEmu) / 9525;
  const fromRow = emu(anchor.from.row), fromColumn = emu(anchor.from.column ?? anchor.from.col);
  if (!(width > 0) || !(height > 0) || !(fromRow >= 0) || !(fromColumn >= 0)
    || !Number.isInteger(fromRow) || !Number.isInteger(fromColumn)) return null;
  const span = (from: number, offsetEmu: unknown, extent: number, limit: number,
    fileSize: (line: number) => number, layoutSize: (line: number) => number): number | null => {
    const offset = Number.isFinite(emu(offsetEmu)) ? emu(offsetEmu) / 9525 : 0;
    const lineSize = (size: (line: number) => number, line: number) => {
      const value = size(line);
      return Number.isFinite(value) && value > 0 ? value : 0;
    };
    // The far marker on the sheet's own grid, from the near marker's line.
    let end = offset + extent, line = from, layoutStart = 0;
    while (line < limit - 1) {
      const size = lineSize(fileSize, line);
      if (end < size) break;
      end -= size;
      layoutStart += lineSize(layoutSize, line);
      line += 1;
    }
    const near = Math.min(Math.max(0, offset), lineSize(layoutSize, from));
    return layoutStart + Math.min(end, lineSize(layoutSize, line)) - near;
  };
  const spanWidth = span(fromColumn, anchor.from.columnOffset ?? anchor.from.colOffset, width, 16_384, file.columnWidth, layout.columnWidth);
  const spanHeight = span(fromRow, anchor.from.rowOffset, height, 1_048_576, file.rowHeight, layout.rowHeight);
  if (spanWidth === null || spanHeight === null || !(spanWidth > 0) || !(spanHeight > 0)) return null;
  return { width: spanWidth, height: spanHeight };
}

/** How far a drawing reaches on the grid before the printer's scale, for the
 * rows and columns the printed range counts: the print scales the grid but a
 * one-cell anchor keeps its extent (and an absolute one its place too), so on
 * the unscaled grid they reach that much further (R457-X08: rq2's
 * oneCellAnchor charts over Arial 10 rows printed x0.969 ran 1 pt past the
 * rows counted and lost their second row page in each column band). */
export function officePrintedDrawingReach(
  frame: readonly [left: number, top: number, width: number, height: number],
  kind: "twoCell" | "oneCell" | "absolute" | undefined,
  scale: OfficePrintScale | undefined,
  /** Printed px the drawing's line reaches past its frame's right and
   *  bottom (a chart's area line, half of it outside: R457-X21). */
  lineReach = 0,
): readonly [left: number, top: number, width: number, height: number] {
  if (lineReach > 0) {
    const [left, top, width, height] = officePrintedDrawingReach(frame, kind, scale);
    const x = scale && scale.x > 0 ? scale.x : 1;
    const y = scale && scale.y > 0 ? scale.y : 1;
    return [left, top, width + lineReach / x, height + lineReach / y];
  }
  if (!scale || (kind !== "oneCell" && kind !== "absolute") || !(scale.x > 0) || !(scale.y > 0)
    || (scale.x === 1 && scale.y === 1)) return frame;
  const [left, top, width, height] = frame;
  if (kind === "absolute") return [left / scale.x, top / scale.y, width / scale.x, height / scale.y];
  return [left, top, width / scale.x, height / scale.y];
}

/** How far past its frame a worksheet shape's outline reaches, px: half its
 * width, for Windows Excel strokes it on the frame's edge as it does a chart
 * area's line -- a text box ending on a column's left edge prints that column
 * for the line's outer half (R468-X41; the API's shape_outline_reach). 0 for
 * a shape with no outline. */
export function officeShapeOutlineReachPx(shape: { readonly stroke?: unknown; readonly strokeWidth?: unknown } | undefined): number {
  const stroke = typeof shape?.stroke === "string" ? shape.stroke.trim().toLowerCase() : "";
  const width = Number(shape?.strokeWidth);
  if (!stroke || stroke === "none" || stroke === "transparent" || !Number.isFinite(width) || width <= 0) return 0;
  return width / 2;
}

/** A drawing's frame on the printed page, in screen pixels: a two-cell anchor
 * spans its cells (both axes scale), a one-cell anchor sits at its cell but
 * keeps its own extent, an absolute anchor keeps both. */
export function officePrintedDrawingFrame(
  frame: readonly [left: number, top: number, width: number, height: number],
  kind: "twoCell" | "oneCell" | "absolute" | undefined,
  scale: OfficePrintScale,
): readonly [left: number, top: number, width: number, height: number] {
  if (scale.x === 1 && scale.y === 1) return frame;
  const [left, top, width, height] = frame;
  if (kind === "absolute") return frame;
  if (kind === "oneCell") return [left * scale.x, top * scale.y, width, height];
  return [left * scale.x, top * scale.y, width * scale.x, height * scale.y];
}
