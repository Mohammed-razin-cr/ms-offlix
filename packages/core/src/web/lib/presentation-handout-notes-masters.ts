/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * View > Handout Master / Notes Master (GAP 15): the page's `handoutMaster` / `notesMaster`, as the server reads and
 * writes them (`apps/api/app/services/file_adapters/pptx/handout_notes_masters.py`, reading row 1319).
 *
 * Microsoft Support, "Create or change a presentation's handout": the handout master's Header, Date, Footer and
 * Page Number placeholders, each switched on or off, moved, sized and formatted, and Background Styles; Slides Per
 * Page and Handout Orientation are the print's and the notes page size's. "Fix broken notes pages in PowerPoint":
 * the notes master's six placeholders (Notes Master Layout) and Reapply Master.
 *
 * Co-editing: `placeholders` is a list keyed by `id` (the placeholder's type), so two people's edits of different
 * placeholders merge; a placeholder's `box` -- and `outline`, and the notes text's `bodyLevels` -- is one whole value
 * (whole-value-paths.registry.ts).
 */

import {
  DEFAULT_PRESENTATION_NOTES_SIZE,
  type PresentationNotesSize,
} from "./presentation-header-footer";

export type MasterKind = "handout" | "notes";
export type HandoutPlaceholderId = "hdr" | "dt" | "ftr" | "sldNum";
export type NotesPlaceholderId = HandoutPlaceholderId | "sldImg" | "body";
export type MasterPlaceholderId = NotesPlaceholderId;
export type MasterAlign = "l" | "ctr" | "r" | "just" | "dist";

/** [x, y, cx, cy] in EMU, the master page's own coordinates. */
export type MasterBox = readonly [number, number, number, number];

export interface MasterPlaceholder {
  readonly id: MasterPlaceholderId;
  readonly box: MasterBox;
  readonly align?: MasterAlign;
  readonly sizeHundredths?: number;
  readonly textSizeHundredths?: number;
  readonly anchor?: "ctr" | "b";
  readonly insets?: readonly [number, number, number, number];
  readonly outline?: { readonly widthEmu: number; readonly color: string };
  readonly noFill?: true;
}

export interface MasterBodyLevel {
  readonly marL: number;
  readonly indent?: number;
  readonly align?: MasterAlign;
  readonly sizeHundredths?: number;
  readonly bold?: true;
  readonly italic?: true;
  readonly color?: string;
  readonly latin?: string;
}

export interface HandoutNotesMaster {
  readonly sourcePart: string;
  readonly placeholders: readonly MasterPlaceholder[];
  readonly background?: { readonly ref?: number; readonly color: string };
  readonly bodyLevels?: readonly MasterBodyLevel[];
  readonly preserve?: true;
}

export const MASTER_PAGE_KEYS: Readonly<Record<MasterKind, "handoutMaster" | "notesMaster">> = {
  handout: "handoutMaster",
  notes: "notesMaster",
};

/** The placeholders each master may hold, in PowerPoint's own order. */
export const MASTER_PLACEHOLDER_IDS: Readonly<Record<MasterKind, readonly MasterPlaceholderId[]>> = {
  handout: ["hdr", "dt", "ftr", "sldNum"],
  notes: ["hdr", "dt", "sldImg", "body", "ftr", "sldNum"],
};

const ALIGNS = new Set(["l", "ctr", "r", "just", "dist"]);
const SCHEME_COLORS = new Set([
  "bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6",
  "hlink", "folHlink", "phClr", "dk1", "lt1", "dk2", "lt2",
]);
const MAX_EMU = 51_206_400;
const PART_PREFIX: Readonly<Record<MasterKind, string>> = {
  handout: "ppt/handoutMasters/",
  notes: "ppt/notesMasters/",
};

const isInt = (value: unknown, low: number, high: number): value is number =>
  typeof value === "number" && Number.isInteger(value) && value >= low && value <= high;
const isColor = (value: unknown): value is string =>
  typeof value === "string" && (SCHEME_COLORS.has(value) || /^#[0-9A-F]{6}$/.test(value));
const isEmuList = (value: unknown, low = 0): value is number[] =>
  Array.isArray(value) && value.length === 4 && value.every((item) => isInt(item, low, MAX_EMU));

function parsePlaceholder(raw: unknown, kind: MasterKind): MasterPlaceholder | null {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const record = raw as Record<string, unknown>;
  const allowed = new Set(["id", "box", "align", "sizeHundredths", "textSizeHundredths", "anchor", "insets", "outline", "noFill"]);
  if (Object.keys(record).some((key) => !allowed.has(key))) return null;
  if (!(MASTER_PLACEHOLDER_IDS[kind] as readonly unknown[]).includes(record.id) || !isEmuList(record.box)) return null;
  if (record.align !== undefined && !ALIGNS.has(record.align as string)) return null;
  for (const key of ["sizeHundredths", "textSizeHundredths"] as const) {
    if (record[key] !== undefined && !isInt(record[key], 100, 400_000)) return null;
  }
  if (record.anchor !== undefined && record.anchor !== "ctr" && record.anchor !== "b") return null;
  if (record.insets !== undefined && !isEmuList(record.insets)) return null;
  if (record.outline !== undefined) {
    const outline = record.outline as Record<string, unknown> | null;
    if (
      !outline || typeof outline !== "object" || Object.keys(outline).sort().join() !== "color,widthEmu"
      || !isInt(outline.widthEmu, 0, 20_116_800) || !isColor(outline.color)
    ) return null;
  }
  if (record.noFill !== undefined && record.noFill !== true) return null;
  return record as unknown as MasterPlaceholder;
}

function parseLevel(raw: unknown): MasterBodyLevel | null {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return null;
  const record = raw as Record<string, unknown>;
  const allowed = new Set(["marL", "indent", "align", "sizeHundredths", "bold", "italic", "color", "latin"]);
  if (Object.keys(record).some((key) => !allowed.has(key)) || !isInt(record.marL, 0, MAX_EMU)) return null;
  if (record.indent !== undefined && !isInt(record.indent, -MAX_EMU, MAX_EMU)) return null;
  if (record.align !== undefined && !ALIGNS.has(record.align as string)) return null;
  if (record.sizeHundredths !== undefined && !isInt(record.sizeHundredths, 100, 400_000)) return null;
  if ((record.bold !== undefined && record.bold !== true) || (record.italic !== undefined && record.italic !== true)) return null;
  if (record.color !== undefined && !isColor(record.color)) return null;
  if (record.latin !== undefined && (typeof record.latin !== "string" || !record.latin || record.latin.length > 120)) return null;
  return record as unknown as MasterBodyLevel;
}

/** The page's master in its one form (`handout_notes_masters.canonical`), or undefined when it is not one. */
export function parseHandoutNotesMaster(kind: MasterKind, raw: unknown): HandoutNotesMaster | undefined {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return undefined;
  const record = raw as Record<string, unknown>;
  const allowed = new Set(["sourcePart", "placeholders", "background", "preserve", ...(kind === "notes" ? ["bodyLevels"] : [])]);
  if (Object.keys(record).some((key) => !allowed.has(key))) return undefined;
  const part = record.sourcePart;
  if (
    typeof part !== "string" || !part.startsWith(PART_PREFIX[kind]) || !part.endsWith(".xml")
    || part.slice(PART_PREFIX[kind].length).includes("/") || part.includes("..") || part.length > 200
  ) return undefined;
  if (!Array.isArray(record.placeholders) || record.placeholders.length > MASTER_PLACEHOLDER_IDS[kind].length) return undefined;
  const placeholders = record.placeholders.map((item) => parsePlaceholder(item, kind));
  if (placeholders.some((item) => item === null)) return undefined;
  if (new Set(placeholders.map((item) => item!.id)).size !== placeholders.length) return undefined;
  if (record.background !== undefined) {
    const background = record.background as Record<string, unknown> | null;
    if (
      !background || typeof background !== "object" || Object.keys(background).some((key) => key !== "ref" && key !== "color")
      || !isColor(background.color) || (background.ref !== undefined && !isInt(background.ref, 0, 2999))
    ) return undefined;
  }
  if (record.bodyLevels !== undefined) {
    if (!Array.isArray(record.bodyLevels) || record.bodyLevels.length === 0 || record.bodyLevels.length > 9) return undefined;
    if (record.bodyLevels.some((level) => parseLevel(level) === null)) return undefined;
  }
  if (record.preserve !== undefined && record.preserve !== true) return undefined;
  return record as unknown as HandoutNotesMaster;
}

/** Whether the page may change this master (one holding more than the page states may not). */
export function masterEditable(master: HandoutNotesMaster | undefined): master is HandoutNotesMaster {
  return Boolean(master) && master!.preserve !== true;
}

/**
 * `master` laid out again for a notes page of `next` size, as PowerPoint does when Notes and Handouts turn (truth
 * handout-notes-masters): every frame scaled by the width and height ratios, except the slide image, which keeps
 * its proportions -- its centre scaled the same way, its size by the smaller ratio. The server's own rule
 * (`handout_notes_masters.rescaled`), number for number.
 */
export function rescaleMaster(
  master: HandoutNotesMaster,
  previous: PresentationNotesSize | undefined,
  next: PresentationNotesSize | undefined,
): HandoutNotesMaster {
  const from = previous ?? DEFAULT_PRESENTATION_NOTES_SIZE;
  const to = next ?? DEFAULT_PRESENTATION_NOTES_SIZE;
  if (from.widthEmu <= 0 || from.heightEmu <= 0 || (from.widthEmu === to.widthEmu && from.heightEmu === to.heightEmu)) return master;
  // Exact fractions, as the server's (`fractions.Fraction`): a box's numbers times 2e7 pass 2^53 in floats.
  const [nw, nh, ow, oh] = [to.widthEmu, to.heightEmu, from.widthEmu, from.heightEmu].map((value) => BigInt(Math.round(value)));
  const scaled = (value: number, n: bigint, d: bigint) => roundRatio(BigInt(Math.round(value)) * n, d);
  // The smaller of the two ratios (nw/ow against nh/oh, compared crosswise).
  const [sn, sd] = nw * oh <= nh * ow ? [nw, ow] : [nh, oh];
  return {
    ...master,
    placeholders: master.placeholders.map((entry) => {
      const [x, y, cx, cy] = entry.box.map((value) => BigInt(Math.round(value)));
      if (entry.id === "sldImg") {
        // left = (x + cx/2)·sx − cx·s/2, over one denominator; the same for top.
        const left = roundRatio((2n * x + cx) * nw * sd - cx * sn * ow, 2n * ow * sd);
        const top = roundRatio((2n * y + cy) * nh * sd - cy * sn * oh, 2n * oh * sd);
        return { ...entry, box: [left, top, roundRatio(cx * sn, sd), roundRatio(cy * sn, sd)].map(clampEmu) as unknown as MasterBox };
      }
      const [bx, by, bcx, bcy] = entry.box;
      return { ...entry, box: [scaled(bx, nw, ow), scaled(by, nh, oh), scaled(bcx, nw, ow), scaled(bcy, nh, oh)].map(clampEmu) as unknown as MasterBox };
    }),
  };
}

const clampEmu = (value: number) => Math.max(0, Math.min(MAX_EMU, value));

/** n / d rounded as Python's round() rounds a Fraction: half to even. `d` > 0. */
function roundRatio(n: bigint, d: bigint): number {
  let q = n / d;
  let r = n % d;
  if (r < 0n) {
    q -= 1n;
    r += d;
  }
  const twice = 2n * r;
  if (twice > d || (twice === d && q % 2n !== 0n)) q += 1n;
  return Number(q);
}

/**
 * The frame a placeholder switched back on takes: PowerPoint's own on a portrait 7.5 x 10 in page (its notes and
 * handout masters), laid out for the page's size by the rule above.
 */
export function defaultMasterPlaceholder(
  kind: MasterKind,
  id: MasterPlaceholderId,
  notesSize: PresentationNotesSize | undefined,
): MasterPlaceholder {
  const corner = { sizeHundredths: 1200 } as const;
  const portrait: Record<MasterPlaceholderId, MasterPlaceholder> = {
    hdr: { id: "hdr", box: [0, 0, 2971800, 458788], align: "l", ...corner },
    dt: { id: "dt", box: [3884613, 0, 2971800, 458788], align: "r", ...corner },
    ftr: { id: "ftr", box: [0, 8685213, 2971800, 458787], anchor: "b", align: "l", ...corner },
    sldNum: { id: "sldNum", box: [3884613, 8685213, 2971800, 458787], anchor: "b", align: "r", ...corner },
    sldImg: {
      id: "sldImg", box: [685800, 1143000, 5486400, 3086100], noFill: true,
      outline: { widthEmu: 12700, color: "#000000" }, anchor: "ctr",
    },
    body: { id: "body", box: [685800, 4400550, 5486400, 3600450] },
  };
  const placed = rescaleMaster(
    { sourcePart: `${PART_PREFIX[kind]}x.xml`, placeholders: [portrait[id]] },
    DEFAULT_PRESENTATION_NOTES_SIZE,
    notesSize,
  );
  return placed.placeholders[0];
}








export function defaultNotesMaster(
  notesSize: PresentationNotesSize | undefined,
  slideSize?: { readonly widthEmu: number; readonly heightEmu: number },
): HandoutNotesMaster {
  return {
    sourcePart: `${PART_PREFIX.notes}notesMaster1.xml`,
    placeholders: MASTER_PLACEHOLDER_IDS.notes.map((id) => {
      const placeholder = defaultMasterPlaceholder("notes", id, notesSize);
      return id === "sldImg" && slideSize ? { ...placeholder, box: notesSlideImageBox(placeholder.box, slideSize) } : placeholder;
    }),
    background: { ref: 1001, color: "bg1" },
    bodyLevels: Array.from({ length: 9 }, (_unused, level) => ({
      marL: level * 457200,
      align: "l" as const,
      sizeHundredths: 1200,
      color: "tx1",
    })),
  };
}

/**
 * The handout master a deck with none of its own is printed by: the one PowerPoint 16 makes (truth new-deck-defaults:
 * its header and date at the top, its footer and slide number at the bottom, 12 pt, the Office theme) -- whose four
 * corners are the default notes master's ({@link defaultMasterPlaceholder}). MRAI's export writes no handout master,
 * and PowerPoint prints a handout of such a file by this one; MRAI's print laid the corners out by margins of its own
 * (Calibri, 0.5 in in) instead (consistency recon K5a).
 */
export function defaultHandoutMaster(notesSize: PresentationNotesSize | undefined): HandoutNotesMaster {
  return {
    sourcePart: `${PART_PREFIX.handout}handoutMaster1.xml`,
    placeholders: MASTER_PLACEHOLDER_IDS.handout.map((id) => defaultMasterPlaceholder("handout", id, notesSize)),
    background: { ref: 1001, color: "bg1" },
  };
}

/**
 * The notes master's slide image frame for a deck's slide size: the slide's shape fitted into PowerPoint 16's frame
 * and centred in it (halves rounded up) -- PowerPoint 16's masters in the local corpus: 16:9 the frame itself, 4:3
 * 1371600, 1143000, 4114800 x 3086100, 3:4 2271713, 1143000, 2314575 x 3086100 (api `notes_slide_image_box`).
 */
export function notesSlideImageBox(
  frame: MasterBox,
  slideSize: { readonly widthEmu: number; readonly heightEmu: number },
): MasterBox {
  const [x, y, width, height] = frame;
  const { widthEmu, heightEmu } = slideSize;
  if (!(widthEmu > 0) || !(heightEmu > 0)) return frame;
  const halfUp = (value: number) => Math.floor(value + 0.5);
  if (widthEmu * height >= heightEmu * width) {
    const fitted = halfUp((width * heightEmu) / widthEmu);
    return [x, y + halfUp((height - fitted) / 2), width, fitted];
  }
  const fitted = halfUp((height * widthEmu) / heightEmu);
  return [x + halfUp((width - fitted) / 2), y, fitted, height];
}

/** Notes Master Layout / the Placeholders group: `id` switched on (in PowerPoint's order) or off. */
export function withMasterPlaceholder(
  kind: MasterKind,
  master: HandoutNotesMaster,
  id: MasterPlaceholderId,
  on: boolean,
  notesSize: PresentationNotesSize | undefined,
): HandoutNotesMaster {
  const has = master.placeholders.some((entry) => entry.id === id);
  if (on === has) return master;
  if (!on) return { ...master, placeholders: master.placeholders.filter((entry) => entry.id !== id) };
  const order = MASTER_PLACEHOLDER_IDS[kind];
  const next = [...master.placeholders, defaultMasterPlaceholder(kind, id, notesSize)];
  next.sort((a, b) => order.indexOf(a.id) - order.indexOf(b.id));
  return { ...master, placeholders: next };
}

/** One placeholder's frame moved or sized (a whole value). */
export function withMasterPlaceholderBox(master: HandoutNotesMaster, id: MasterPlaceholderId, box: MasterBox): HandoutNotesMaster {
  return {
    ...master,
    placeholders: master.placeholders.map((entry) => (entry.id === id ? { ...entry, box: [...box] as unknown as MasterBox } : entry)),
  };
}

/** The notes text's level `index` (0-based) changed: size, bold, italic. */
export function withMasterBodyLevel(
  master: HandoutNotesMaster,
  index: number,
  patch: { sizeHundredths?: number; bold?: boolean; italic?: boolean },
): HandoutNotesMaster {
  const levels = master.bodyLevels;
  if (!levels || index < 0 || index >= levels.length) return master;
  const next = levels.map((level, at) => {
    if (at !== index) return level;
    const out: Record<string, unknown> = { ...level };
    if (patch.sizeHundredths !== undefined) out.sizeHundredths = patch.sizeHundredths;
    for (const key of ["bold", "italic"] as const) {
      if (patch[key] === true) out[key] = true;
      else if (patch[key] === false) delete out[key];
    }
    return out as unknown as MasterBodyLevel;
  });
  return { ...master, bodyLevels: next };
}

/** Background Styles' solid colour (or back to the theme's background, PowerPoint's own bg1 reference). */
export function withMasterBackground(master: HandoutNotesMaster, color: string | null): HandoutNotesMaster {
  return { ...master, background: color === null ? { ref: 1001, color: "bg1" } : { color } };
}

/**
 * A notes page's own layout (GAP 15 commit 3b, reading row 1320; `pptx/notes_page_layout`): `slide.notesLayout`
 * states only what the page does not take from the notes master -- a frame of its own for the slide image or the
 * notes, or `null` when that placeholder is not on the page. `{ preserve: true }`: a page kept as it is.
 */
export type NotesLayoutId = "sldImg" | "body";
export type SlideNotesLayout =
  | { readonly preserve: true }
  | { readonly sldImg?: MasterBox | null; readonly body?: MasterBox | null };

export function parseSlideNotesLayout(raw: unknown): SlideNotesLayout | undefined {
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) return undefined;
  const record = raw as Record<string, unknown>;
  if (record.preserve === true && Object.keys(record).length === 1) return { preserve: true };
  const out: { sldImg?: MasterBox | null; body?: MasterBox | null } = {};
  for (const [key, value] of Object.entries(record)) {
    if (key !== "sldImg" && key !== "body") return undefined;
    if (value === null) {
      out[key] = null;
      continue;
    }
    if (!Array.isArray(value) || value.length !== 4 || !value.every((n) => Number.isInteger(n) && n >= 0 && n <= MAX_EMU)) return undefined;
    out[key] = value as unknown as MasterBox;
  }
  return Object.keys(out).length ? out : undefined;
}

export const notesLayoutKeptAsItIs = (layout: SlideNotesLayout | undefined): boolean =>
  Boolean(layout && "preserve" in layout && layout.preserve);

/** Where the page draws its slide image and its notes: its own frame, the master's, or null (not on the page). */
export function notesPageBoxes(
  master: HandoutNotesMaster | undefined,
  layout: SlideNotesLayout | undefined,
): Record<NotesLayoutId, MasterBox | null> {
  const own = layout && !notesLayoutKeptAsItIs(layout) ? (layout as { sldImg?: MasterBox | null; body?: MasterBox | null }) : {};
  const fromMaster = (id: NotesLayoutId) => master?.placeholders.find((entry) => entry.id === id)?.box ?? null;
  return {
    sldImg: own.sldImg === undefined ? fromMaster("sldImg") : own.sldImg,
    body: own.body === undefined ? fromMaster("body") : own.body,
  };
}

/**
 * Notes Layout's OK (Microsoft Support, "Fix broken notes pages in PowerPoint"): Slide image / Body unchecked take
 * that placeholder off the page; checked keep it -- where it is, or where the master has it with Reapply master
 * (and a placeholder brought back is the master's). The slide as it becomes, or the slide itself when nothing
 * changes; Body unchecked takes the page's notes with it.
 */
export function slideWithNotesLayout<S extends { notes?: string; notesLayout?: unknown }>(
  slide: S,
  choice: { readonly reapplyMaster: boolean; readonly slideImage: boolean; readonly body: boolean },
): S {
  const current = parseSlideNotesLayout(slide.notesLayout);
  if (notesLayoutKeptAsItIs(current)) return slide;
  const own = (current ?? {}) as { sldImg?: MasterBox | null; body?: MasterBox | null };
  const next: { sldImg?: MasterBox | null; body?: MasterBox | null } = {};
  for (const [id, on] of [["sldImg", choice.slideImage], ["body", choice.body]] as const) {
    if (!on) next[id] = null;
    else if (!choice.reapplyMaster && own[id]) next[id] = own[id];
  }
  const same = (a: MasterBox | null | undefined, b: MasterBox | null | undefined) =>
    a === b || (Array.isArray(a) && Array.isArray(b) && a.every((value, index) => value === b[index]));
  if (same(next.sldImg, own.sldImg) && same(next.body, own.body)) return slide;
  const out = { ...slide } as S & { notesLayout?: unknown };
  if (Object.keys(next).length) out.notesLayout = next;
  else delete out.notesLayout;
  if (next.body === null) delete out.notes;
  return out;
}
