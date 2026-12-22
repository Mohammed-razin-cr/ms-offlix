/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import source from "./presentation-office-body-ladder.json";

/** One outline level of an inherited ladder. EMU for indents, points for sizes. */
export interface OfficeBodyLevel {
  readonly marL: number;
  readonly indent: number;
  /** `a:defRPr@sz` in points. */
  readonly sizePt?: number;
  /** Space before / after, in points (`a:spcPts`). */
  readonly spaceBeforePt?: number;
  readonly spaceAfterPt?: number;
  /** Space before / after as a fraction of a single line (`a:spcPct`, 0.2 = 20 %; the data's negative values). */
  readonly spaceBeforePct?: number;
  readonly spaceAfterPct?: number;
  /** `a:lnSpc/a:spcPct` as a multiple (0.9 = 90 %). */
  readonly lineSpacing?: number;
  /** `a:lnSpc/a:spcPts` in points. */
  readonly lineSpacingPt?: number;
  /** The level's marker: a glyph (with its face), a numbering scheme, or none. */
  readonly marker?:
    | { readonly char: string; readonly typeface?: string }
    | { readonly autoNum: string };
  /** `a:buClr` as a scheme slot (after the layout's colour map) or `#rrggbb`. */
  readonly markerColor?: string;
  readonly markerColorMods?: ReadonlyArray<readonly [string, number]>;
  /** `a:buSzPct`, thousandths of a percent. */
  readonly markerSizePct?: number;
  /** `a:defRPr@spc`, points: the level's character spacing (K9g). */
  readonly letterSpacingPt?: number;
  /** `a:defRPr@kern`, points: the size from which the level's runs are kerned (0: never; K9m). */
  readonly kerningPt?: number;
}

type RawLevel = ReadonlyArray<unknown>;

type RawRect = [number, number, number, number];

/** A colour a slot's picture draws by: a scheme slot or `#rrggbb`, its mods (alpha apart) and its alpha (K9p). */
interface RawSlotColor { slot?: string; srgb?: string; mods?: Array<[string, number]>; alpha?: number }
/** What a picture in the slot draws by (K9p): its outer shadow and its solid line. */
interface RawSlotStyle {
  shadow?: { blurRad?: number; dist?: number; dir?: number; algn?: string; color: RawSlotColor };
  line?: { w: number; color: RawSlotColor };
}
/** A slot's geometry: its preset and adjust values (and, a picture slot, its style), or null for a rect (K9h). */
type RawGeometry = [string, Record<string, number>] | [string, Record<string, number>, RawSlotStyle] | null;

interface RawTheme {
  ladders: number[][];
  layouts: Record<string, Array<number | null>>;
  own: Record<string, string[][]>;
  xfrm: Record<string, number[]>;
  geom?: Record<string, RawGeometry[]>;
  master: { title?: RawRect; body?: RawRect };
  variants?: Record<
    string,
    {
      layouts?: Record<string, Array<number | null>>;
      own?: Record<string, string[][]>;
      xfrm?: Record<string, number[]>;
      geom?: Record<string, RawGeometry[]>;
      master?: { title?: RawRect; body?: RawRect };
    }
  >;
}

/** `[percent | null, points | null] | null`: a spacing as a fraction of single or in points (`titles`). */
type RawSpacing = [number | null, number | null] | null;
/** A title slot's level one: its line spacing, its space before, and (where stated) its character spacing in points
 * and its kerning threshold in points (K9m; the spacing null where only the threshold is stated). */
type RawTitleLevel = [RawSpacing, RawSpacing] | [RawSpacing, RawSpacing, number] | [RawSpacing, RawSpacing, number | null, number];
interface RawTitles {
  layouts: Record<string, RawTitleLevel>;
  variants?: Record<string, Record<string, RawTitleLevel>>;
}

const catalog = source as unknown as {
  levels: RawLevel[];
  themes: Record<string, RawTheme>;
  titles?: Record<string, RawTitles>;
};

/** What a title slot's paragraph inherits of its spacing (`apps/api/scripts/generate_presentation_title_ladder.py`). */
export interface OfficeTitleLevel {
  /** `a:lnSpc/a:spcPct` as a fraction of single (0.9). */
  readonly lineSpacing?: number;
  /** `a:lnSpc/a:spcPts`, points. */
  readonly lineSpacingPt?: number;
  readonly spaceBeforePt?: number;
  /** `a:defRPr@spc`, points: the character spacing the title's text inherits (K9g: Parcel's 2, Savon's -1). */
  readonly letterSpacingPt?: number;
  /** `a:defRPr@kern`, points: the size from which the title's runs are kerned (0: never; K9m). */
  readonly kerningPt?: number;
}

/**
 * The level-one spacing an MRAI layout's TITLE slot inherits under an Office theme variant -- the layout's title
 * placeholder list style, the master's, the master's title style, the closest stating it (an Office theme's titles
 * are at 90 %) -- or null where the catalog lacks the theme (consistency recon K9).
 */
export function officeTitleLevel(themeId: string, variantId: string, layoutId: string): OfficeTitleLevel | null {
  const titles = catalog.titles && Object.prototype.hasOwnProperty.call(catalog.titles, themeId)
    ? catalog.titles[themeId]
    : undefined;
  if (!titles) return null;
  const raw = titles.variants?.[variantId]?.[layoutId] ?? titles.layouts[layoutId] ?? titles.layouts["*"];
  if (!raw) return null;
  const [line, before, letter, kern] = raw as [RawSpacing, RawSpacing, (number | null)?, number?];
  const level: { -readonly [K in keyof OfficeTitleLevel]: OfficeTitleLevel[K] } = {};
  if (typeof letter === "number" && Number.isFinite(letter)) level.letterSpacingPt = letter;
  if (typeof kern === "number" && Number.isFinite(kern) && kern >= 0) level.kerningPt = kern;
  if (line?.[0] != null) level.lineSpacing = line[0];
  else if (line?.[1] != null) level.lineSpacingPt = line[1];
  if (before?.[1] != null) level.spaceBeforePt = before[1];
  return level;
}

function spacingPoints(raw: unknown): number | undefined {
  return typeof raw === "number" && raw > 0 ? raw / 100 : undefined;
}

/** A spacing the data states as a percentage (`a:spcPct`, written negative): the fraction of a single line. */
function spacingPercent(raw: unknown): number | undefined {
  return typeof raw === "number" && raw < 0 ? -raw / 100_000 : undefined;
}

function decodeLevel(raw: RawLevel): OfficeBodyLevel {
  const [marL, indent, sz, , before, after, line, bu, buFont, buClr, buClrMods, buSzPct, buAutoNum, spc, kern] = raw;
  const level: {
    -readonly [K in keyof OfficeBodyLevel]: OfficeBodyLevel[K];
  } = {
    marL: typeof marL === "number" ? marL : 0,
    indent: typeof indent === "number" ? indent : 0,
  };
  if (typeof sz === "number" && sz > 0) level.sizePt = sz / 100;
  const spaceBeforePt = spacingPoints(before);
  if (spaceBeforePt !== undefined) level.spaceBeforePt = spaceBeforePt;
  const spaceAfterPt = spacingPoints(after);
  if (spaceAfterPt !== undefined) level.spaceAfterPt = spaceAfterPt;
  const spaceBeforePct = spacingPercent(before);
  if (spaceBeforePct !== undefined) level.spaceBeforePct = spaceBeforePct;
  const spaceAfterPct = spacingPercent(after);
  if (spaceAfterPct !== undefined) level.spaceAfterPct = spaceAfterPct;
  if (typeof line === "number" && line < 0) level.lineSpacing = -line / 100_000;
  else if (typeof line === "number" && line > 0) level.lineSpacingPt = line / 100;
  // A blank glyph (some themes state `char=" "`) draws nothing either.
  if (typeof bu === "string" && bu.trim()) {
    level.marker =
      typeof buFont === "string" && buFont ? { char: bu, typeface: buFont } : { char: bu };
  } else if (typeof buAutoNum === "string" && buAutoNum) {
    level.marker = { autoNum: buAutoNum };
  }
  if (typeof buClr === "string" && buClr) level.markerColor = buClr;
  if (Array.isArray(buClrMods)) {
    level.markerColorMods = buClrMods.flatMap((entry) =>
      Array.isArray(entry) && typeof entry[0] === "string" && typeof entry[1] === "number"
        ? [[entry[0], entry[1]] as const]
        : [],
    );
  }
  if (typeof buSzPct === "number" && buSzPct > 0) level.markerSizePct = buSzPct;
  // `a:defRPr@spc` in hundredths of a point (K9g): the level's character spacing.
  if (typeof spc === "number" && spc !== 0) level.letterSpacingPt = spc / 100;
  // `a:defRPr@kern` in hundredths of a point (K9m): where the chain states it (0 is a value: never kerned).
  if (typeof kern === "number" && Number.isFinite(kern) && kern >= 0) level.kerningPt = kern / 100;
  return Object.freeze(level);
}

const LEVELS: readonly OfficeBodyLevel[] = catalog.levels.map(decodeLevel);

/**
 * The ladder of one slot of an MRAI layout under an Office theme variant, in
 * the editor's pour order (the same slots `presentationOfficeLayoutFrames`
 * returns), or null for a title slot / anything the catalog lacks.
 */
export function officeBodyLadder(
  themeId: string,
  variantId: string,
  layoutId: string,
  slot: number,
): readonly OfficeBodyLevel[] | null {
  const theme = Object.prototype.hasOwnProperty.call(catalog.themes, themeId)
    ? catalog.themes[themeId]
    : undefined;
  if (!theme) return null;
  const slots = theme.variants?.[variantId]?.layouts?.[layoutId] ?? theme.layouts[layoutId];
  const index = slots?.[slot];
  if (typeof index !== "number") return null;
  const ladder = theme.ladders[index];
  if (!ladder) return null;
  const levels = ladder.map((position) => LEVELS[position]);
  return levels.every(Boolean) ? levels : null;
}

/** A run attribute a master text style states: size, bold, italic, colour. */
export type OfficeRunAttribute = "s" | "b" | "i" | "c";

/**
 * Per level (one for a title slot, five for a body slot), the run attributes
 * the slot's own placeholder list style states, which a master text-style
 * edit therefore does not reach. Empty sets where the catalog lacks the slot.
 */
export function officeSlotOwnAttributes(
  themeId: string,
  variantId: string,
  layoutId: string,
  slot: number,
): ReadonlyArray<ReadonlySet<OfficeRunAttribute>> {
  const theme = Object.prototype.hasOwnProperty.call(catalog.themes, themeId)
    ? catalog.themes[themeId]
    : undefined;
  const flags =
    theme?.variants?.[variantId]?.own?.[layoutId]?.[slot] ?? theme?.own?.[layoutId]?.[slot] ?? [];
  return flags.map(
    (entry) => new Set(entry.split("").filter((flag): flag is OfficeRunAttribute => "sbic".includes(flag))),
  );
}

function catalogTheme(themeId: string): RawTheme | undefined {
  return Object.prototype.hasOwnProperty.call(catalog.themes, themeId)
    ? catalog.themes[themeId]
    : undefined;
}

/**
 * Whether the slot's layout placeholder states its own position and size
 * (`a:xfrm` on the layout): a slot that does not inherits the master
 * placeholder's frame, so moving the master's title or body moves it.
 */
export function officeSlotOwnsGeometry(
  themeId: string,
  variantId: string,
  layoutId: string,
  slot: number,
): boolean {
  const theme = catalogTheme(themeId);
  const flags = theme?.variants?.[variantId]?.xfrm?.[layoutId] ?? theme?.xfrm?.[layoutId];
  return flags?.[slot] !== 0;
}

/** A colour of a slot's picture style: a scheme slot (resolved against the deck's colours) or `#rrggbb`. */
export interface OfficeSlotColor {
  readonly slot?: string;
  readonly srgb?: string;
  readonly mods?: ReadonlyArray<readonly [string, number]>;
  /** DrawingML alpha, 100000 = opaque. */
  readonly alpha: number;
}

/** The preset geometry a placeholder slot lays its words out in (K9h), and what a picture in it draws by (K9p). */
export interface OfficeSlotGeometry {
  readonly preset: string;
  readonly adjust: Readonly<Record<string, number>>;
  /** The layout's `a:outerShdw` (EMU, 1/60000 degree). */
  readonly shadow?: { readonly blurRad: number; readonly dist: number; readonly dir: number; readonly algn: string; readonly color: OfficeSlotColor };
  /** The layout's solid `a:ln`, its width in EMU. */
  readonly line?: { readonly width: number; readonly color: OfficeSlotColor };
}

function slotColor(raw: RawSlotColor | undefined): OfficeSlotColor | null {
  if (!raw || (typeof raw.slot !== "string" && typeof raw.srgb !== "string")) return null;
  return {
    ...(typeof raw.slot === "string" ? { slot: raw.slot } : {}),
    ...(typeof raw.srgb === "string" ? { srgb: raw.srgb } : {}),
    ...(Array.isArray(raw.mods) ? { mods: raw.mods.filter((m) => Array.isArray(m) && typeof m[0] === "string" && typeof m[1] === "number") } : {}),
    alpha: typeof raw.alpha === "number" ? raw.alpha : 100_000,
  };
}

/**
 * The geometry an Office theme layout's slot inherits (K9h; the layout placeholder's own `a:prstGeom`, else its master
 * placeholder's): Ion's Picture with Caption picture is a roundRect (adj 1858), whose words PowerPoint lays out in
 * the geometry's text rectangle, 1.37 pt in from each edge. Null for a rect or a slot the catalog lacks.
 */
export function officeSlotGeometry(
  themeId: string,
  variantId: string,
  layoutId: string,
  slot: number,
): OfficeSlotGeometry | null {
  const theme = catalogTheme(themeId);
  const slots = theme?.variants?.[variantId]?.geom?.[layoutId] ?? theme?.geom?.[layoutId];
  const raw = slots?.[slot];
  if (!Array.isArray(raw) || typeof raw[0] !== "string" || !raw[0]) return null;
  const style = (raw[2] && typeof raw[2] === "object" ? raw[2] : {}) as RawSlotStyle;
  const shadowColor = slotColor(style.shadow?.color);
  const lineColor = slotColor(style.line?.color);
  return {
    preset: raw[0],
    adjust: raw[1] && typeof raw[1] === "object" ? raw[1] : {},
    ...(style.shadow && shadowColor
      ? { shadow: { blurRad: style.shadow.blurRad ?? 0, dist: style.shadow.dist ?? 0, dir: style.shadow.dir ?? 0, algn: style.shadow.algn ?? "b", color: shadowColor } }
      : {}),
    ...(style.line && lineColor && style.line.w > 0 ? { line: { width: style.line.w, color: lineColor } } : {}),
  };
}

/** A frame in EMU on the 16:9 catalog slide (12192000 x 6858000). */
export interface OfficeCatalogRect {
  readonly x: number;
  readonly y: number;
  readonly cx: number;
  readonly cy: number;
}

/** The master's own title and body placeholder frames. */
export function officeMasterCatalogFrames(
  themeId: string,
  variantId: string,
): { title?: OfficeCatalogRect; body?: OfficeCatalogRect } {
  const theme = catalogTheme(themeId);
  const raw = theme?.variants?.[variantId]?.master ?? theme?.master ?? {};
  const rect = (value: RawRect | undefined) =>
    value ? { x: value[0], y: value[1], cx: value[2], cy: value[3] } : undefined;
  const result: { title?: OfficeCatalogRect; body?: OfficeCatalogRect } = {};
  const title = rect(raw.title);
  const body = rect(raw.body);
  if (title) result.title = title;
  if (body) result.body = body;
  return result;
}
