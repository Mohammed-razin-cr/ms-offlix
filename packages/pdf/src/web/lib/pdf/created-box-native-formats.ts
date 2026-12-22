/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { PdfTextEditingContextRibbonAction } from "../../components/notebook/contents/pdf/PdfTextEditingContextRibbon";
import { pdfTextListKindOf } from "./text-list";
import { TEXTBOX_FONT_FAMILY_OPTIONS } from "./text-box-font-options";
import { tryClassifyFontName } from "./font-resolve";
import { isPdfLatinTwinCharacter } from "./native-text-box-roundtrip";
import { isPdfWinAnsiCharacter } from "./text-box-runs";

/** The name the bundled Noto Sans SC is written under in a PDF -- the face a
 * plain new box is typed and written in, as its line's ribbon names it
 * (engine/native/font-extension-package PDF_NATIVE_FALLBACK_FONT_NAME; that
 * module carries the font writer, so the name is stated here). */
export const PDF_NATIVE_FALLBACK_FONT_NAME = "MRNoteNotoSansSC";
/** The font list's entry for that face on a new box: choosing it takes a
 * picked family off the box. */
export const PDF_CREATED_BOX_WRITTEN_FACE_OPTION = "pdf-created-box-written-face";

/** The fields of a made box this reads (a subset of PdfTextBoxEdit). */
export type CreatedBoxFormatFields = Readonly<{
  text?: string;
  fontSize?: number;
  fontFamily?: string;
  sourceFontName?: string;
  officeFamily?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  textScript?: "superscript" | "subscript";
  align?: string;
  justify?: boolean;
  distributed?: boolean;
  angle?: number;
  lineSpacing?: number;
  characterSpacing?: number;
  firstLineIndent?: number;
  leftIndent?: number;
}>;

/** The formats a native line takes, carried from a made box. Spacings and
 * indents are fractions of the page's height, as the box keeps them. */
export type CreatedBoxNativeFormats = Readonly<{
  family?: string;
  bold?: true;
  italic?: true;
  underline?: true;
  strikethrough?: true;
  script?: "superscript" | "subscript";
  alignment?: "center" | "right" | "justify" | "distributed";
  lineSpacing?: number;
  characterSpacing?: number;
  firstLineIndent?: number;
  leftIndent?: number;
  quarterTurns?: 1 | 2 | 3;
}>;

/** Word's default tab stop: one Increase Indent (points). */
const INDENT_STEP_POINTS = 36;

/**
 * `edit` without the formats a native line takes (`plain`: what is written as
 * the first words' plain page text, and judged for the text-box writer), and
 * those formats (`formats`, null when none).
 */
export function splitCreatedBoxNativeFormats<E extends CreatedBoxFormatFields>(
  edit: E,
): Readonly<{ plain: E; formats: CreatedBoxNativeFormats | null }> {
  const formats: {
    -readonly [K in keyof CreatedBoxNativeFormats]: CreatedBoxNativeFormats[K];
  } = {};
  const plain: Record<string, unknown> = { ...edit };
  const take = (key: keyof CreatedBoxFormatFields) => { delete plain[key]; };
  // A font picked for the box: by the name the native line's list knows it
  // by. (The plain append writes the bundled face only: the pick was lost.)
  const family = edit.officeFamily || (edit.fontFamily ? edit.sourceFontName : undefined);
  if (family) {
    formats.family = family;
    take("officeFamily");
    take("fontFamily");
    take("sourceFontName");
  }
  for (const key of ["bold", "italic", "underline", "strikethrough"] as const) {
    if (edit[key]) {
      formats[key] = true;
      take(key);
    }
  }
  if (edit.textScript === "superscript" || edit.textScript === "subscript") {
    formats.script = edit.textScript;
    take("textScript");
  }
  if (edit.distributed) formats.alignment = "distributed";
  else if (edit.justify) formats.alignment = "justify";
  else if (edit.align === "center" || edit.align === "right") formats.alignment = edit.align;
  if (formats.alignment) {
    take("distributed");
    take("justify");
    plain.align = "left";
  }
  const angle = typeof edit.angle === "number" ? ((Math.round(edit.angle) % 360) + 360) % 360 : 0;
  if (angle === 90 || angle === 180 || angle === 270) {
    formats.quarterTurns = (angle / 90) as 1 | 2 | 3;
    plain.angle = 0;
  }
  for (const key of ["lineSpacing", "characterSpacing"] as const) {
    const value = edit[key];
    if (typeof value === "number" && Number.isFinite(value) && value !== 0) {
      formats[key] = value;
      take(key);
    }
  }
  // A list's hanging indent is its markers' (typed as words): the markers
  // stay words, the hang goes with them.
  const listed = typeof edit.text === "string" && Boolean(pdfTextListKindOf(edit.text));
  if (!listed) {
    for (const key of ["firstLineIndent", "leftIndent"] as const) {
      const value = edit[key];
      if (typeof value === "number" && Number.isFinite(value) && value !== 0) {
        formats[key] = value;
        take(key);
      }
    }
  }
  return {
    plain: plain as E,
    formats: Object.keys(formats).length > 0 ? formats : null,
  };
}

/**
 * The native line's ribbon commands that set `formats` on its words, as the
 * reader would press them (each toggle once: the new line is plain).
 * `pageHeightPoints`: the page's height on paper, which the box's
 * fractions are of.
 */
export function createdBoxNativeFormatActions(
  formats: CreatedBoxNativeFormats,
  pageHeightPoints: number | null,
): PdfTextEditingContextRibbonAction[] {
  const actions: PdfTextEditingContextRibbonAction[] = [];
  if (formats.family) actions.push({ type: "fontFamily", value: formats.family });
  for (const control of ["bold", "italic", "underline", "strikethrough"] as const) {
    if (formats[control]) actions.push({ type: "toggle", control });
  }
  if (formats.script) actions.push({ type: "toggle", control: formats.script });
  if (formats.alignment) actions.push({ type: "alignment", value: formats.alignment });
  const points = (value: number | undefined) =>
    typeof value === "number" && pageHeightPoints && pageHeightPoints > 0
      ? Math.round(value * pageHeightPoints * 100) / 100
      : null;
  for (const control of ["lineSpacing", "characterSpacing", "firstLineIndent"] as const) {
    const value = points(formats[control]);
    if (value !== null) actions.push({ type: "number", control, value });
  }
  const indent = points(formats.leftIndent);
  if (indent !== null && indent > 0) {
    for (let step = 0; step < Math.min(16, Math.round(indent / INDENT_STEP_POINTS)); step += 1) {
      actions.push({ type: "indent", direction: "increase" });
    }
  }
  for (let turn = 0; turn < (formats.quarterTurns ?? 0); turn += 1) {
    actions.push({ type: "rotate", direction: "right" });
  }
  return actions;
}

/**
 * Whether a made box's face is one the plain page-text append cannot set.
 * The append (the native content append) writes the bundled Noto Sans SC
 * only; the text-box writer sets a box's face by its class (sans, serif,
 * mono: the base-14 face and its metric twin for Latin, Greek and Cyrillic,
 * the bundled CJK face for the rest).
 *
 * - A family picked from the box's font list (Helvetica, Times New Roman,
 *   Courier New, the CJK sans and serif) is the writer's to set: written as
 *   plain page text the pick was dropped without a word.
 * - A line of the page that became a box (convertLineToCreatedBox: the
 *   engine refused to set it in place, or its format could not be proved)
 *   keeps its face's name; one in a serif or mono face was written back in
 *   the sans append -- a Times line turned Noto Sans the moment its edit
 *   left the line editor.
 *
 * Only where the writer takes the words in that face: serif and mono with
 * text it draws in them (Windows-1252 and the twin's letters); CJK in such
 * a face is set in the bundled sans by either writer, so the append keeps it
 * (and its one-step Undo).
 */
export function pdfCreatedTextBoxFaceNeedsWriter(
  edit: Readonly<{ text?: string; fontFamily?: string; sourceFontName?: string; officeFamily?: string }>,
): boolean {
  if (edit.officeFamily) return false;
  const picked = edit.fontFamily
    ? TEXTBOX_FONT_FAMILY_OPTIONS.find((option) =>
      option.stack === edit.fontFamily && option.sourceFontName === edit.sourceFontName) ?? null
    : null;
  // As the writer reads it: the source font's name before the CSS stack.
  const named = picked?.sourceFontName ?? (edit.sourceFontName || edit.fontFamily);
  if (!named || named === PDF_NATIVE_FALLBACK_FONT_NAME) return false;
  const face = tryClassifyFontName(named) ?? "sans";
  if (face === "sans") return picked !== null;
  return [...(edit.text ?? "")].every((character) =>
    /\s/u.test(character) || isPdfWinAnsiCharacter(character) || isPdfLatinTwinCharacter(character));
}
