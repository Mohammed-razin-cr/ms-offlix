/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A picture put into an EMPTY layout placeholder, placed as PowerPoint places it (GAP K9q; truth k9q-insert r1, every
 * way in -- Insert > Pictures with the placeholder selected, its icon, a drop, Home > Paste -- the same):
 *
 * - a picture placeholder keeps its frame and the picture is cropped to Fill about the centre (`a:srcRect`), a small
 *   picture scaled up with it; the picture states no geometry of its own, so it is drawn in the layout's;
 * - a content placeholder shows the WHOLE picture: at its natural 96-DPI size, scaled down (never up) to fit the
 *   frame, centred in it, uncropped -- its frame is its own (`a:xfrm`) from then on.
 *
 * Either way the picture becomes the placeholder's content: it keeps the placeholder's `placeholder` and `role`, so
 * the download writes it on the placeholder (`p:ph`) and a layout change moves it with the slot.
 */

import { EMU_PER_96_DPI_PIXEL } from "./office-picture-fit";
import { pictureFillCropRect } from "./presentation-crop-group";

export type PlaceholderPictureKind = "picture" | "content";

export interface PlaceholderFrame {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

type BlockRecord = { readonly [key: string]: unknown };

function finite(value: unknown): number | null {
  return typeof value === "number" && Number.isFinite(value) ? value : null;
}

function hasWords(record: BlockRecord): boolean {
  if (String(record.text ?? "").trim() !== "") return true;
  const paragraphs = record.paragraphs;
  return (
    Array.isArray(paragraphs) &&
    paragraphs.some(
      (paragraph) =>
        !!paragraph &&
        typeof paragraph === "object" &&
        String((paragraph as BlockRecord).text ?? "").trim() !== "",
    )
  );
}

/** The package placeholder an imported block is (`source.slideId` + `shapeId`), or null for the deck's own. */
function importedSource(block: BlockRecord): BlockRecord | null {
  const source = block.source as BlockRecord | undefined;
  return source && typeof source === "object" && source.slideId && source.shapeId ? source : null;
}

/**
 * The kind of empty placeholder `block` is that a picture can go into, or null: the deck's own picture or content
 * placeholder (a text block naming it), or one an imported file holds (GAP K9r) -- its `p:ph type="pic"` or `obj`,
 * read as a text block or a shape with no words (and no picture fill), never a SmartArt shape.
 */
export function emptyPicturePlaceholderKind(block: BlockRecord | null | undefined): PlaceholderPictureKind | null {
  if (!block || hasWords(block)) return null;
  const imported = importedSource(block);
  if (imported) {
    if (block.type !== "text" && block.type !== "shape") return null;
    if (imported.nativeSmartArtView || block.groupId) return null;
    const fillImage = block.fillImage as BlockRecord | undefined;
    if (fillImage && typeof fillImage.url === "string" && fillImage.url) return null;
    const kind = imported.placeholderType ?? block.placeholderType;
    return kind === "pic" ? "picture" : kind === "obj" ? "content" : null;
  }
  if (block.type !== "text") return null;
  if (block.placeholder === "picture") return "picture";
  if (block.placeholder === "content" && block.role === "content") return "content";
  return null;
}

/**
 * The fields a placeholder hands to the picture that fills it: its `placeholder` and `role` (the deck's own, or its
 * kind's for an imported one), and for an imported one also its id, name, stacking and `source` whole -- the package
 * shape the picture is written in place of (GAP K9r): the save writes the picture on that placeholder, and Undo
 * puts the placeholder back as it was.
 */
export function placeholderPictureIdentity(holder: BlockRecord, kind: PlaceholderPictureKind): Record<string, unknown> {
  const imported = importedSource(holder);
  if (!imported) {
    return {
      ...(typeof holder.placeholder === "string" ? { placeholder: holder.placeholder } : {}),
      ...(typeof holder.role === "string" ? { role: holder.role } : {}),
    };
  }
  return {
    id: holder.id,
    placeholder: kind,
    role: kind,
    source: holder.source,
    ...Object.fromEntries(
      ["name", "zIndex", "sourceOrder", "placeholderType"]
        .filter((key) => holder[key] !== undefined)
        .map((key) => [key, holder[key]]),
    ),
  };
}

/** The placeholder's frame, or null when it states none. */
export function placeholderFrame(block: BlockRecord | null | undefined): PlaceholderFrame | null {
  if (!block) return null;
  const left = finite(block.left);
  const top = finite(block.top);
  const width = finite(block.width);
  const height = finite(block.height);
  if (left === null || top === null || width === null || height === null || width <= 0 || height <= 0) return null;
  return { left, top, width, height };
}

/**
 * Where a picture of `pixelWidth` x `pixelHeight` goes in a placeholder of `kind` on `frame` (EMU), and its crop:
 * the frame and a Fill crop for a picture placeholder (no crop when the aspects agree), the fitted, centred frame and
 * no crop for a content placeholder. Null when the picture's size is unknown.
 */
export function placeholderPictureGeometry(
  kind: PlaceholderPictureKind,
  frame: PlaceholderFrame,
  pixelWidth: unknown,
  pixelHeight: unknown,
): (PlaceholderFrame & { readonly cropRect?: { x: number; y: number; w: number; h: number } }) | null {
  const pw = finite(pixelWidth);
  const ph = finite(pixelHeight);
  if (pw === null || ph === null || pw <= 0 || ph <= 0) return null;
  if (kind === "picture") {
    const crop = pictureFillCropRect(pw, ph, frame.width, frame.height);
    const identity = !crop || (crop.x === 0 && crop.y === 0 && crop.w === 1 && crop.h === 1);
    return { ...frame, ...(identity ? {} : { cropRect: crop }) };
  }
  const naturalWidth = pw * EMU_PER_96_DPI_PIXEL;
  const naturalHeight = ph * EMU_PER_96_DPI_PIXEL;
  const scale = Math.min(1, frame.width / naturalWidth, frame.height / naturalHeight);
  const width = Math.max(1, Math.round(naturalWidth * scale));
  const height = Math.max(1, Math.round(naturalHeight * scale));
  return {
    left: Math.round(frame.left + (frame.width - width) / 2),
    top: Math.round(frame.top + (frame.height - height) / 2),
    width,
    height,
  };
}







export const OWN_RECT_GEOMETRY = "rect";

/** Whether a picture states its own rect (see {@link OWN_RECT_GEOMETRY}). */
export function statesOwnRect(block: BlockRecord): boolean {
  return block.ownGeometry === OWN_RECT_GEOMETRY;
}

export type CopiedPictureShape = {
  clipShape?: string;
  clipShapeAdjustments?: unknown;
  clipCustomPath?: unknown;
  ownGeometry?: typeof OWN_RECT_GEOMETRY;
};






export function copiedPictureShape(shown: BlockRecord): CopiedPictureShape {
  if (shown.clipCustomPath !== undefined) return { clipCustomPath: shown.clipCustomPath };
  const clipShape = typeof shown.clipShape === "string" && shown.clipShape !== "" && shown.clipShape !== "rect"
    ? shown.clipShape
    : null;
  if (!clipShape) return { ownGeometry: OWN_RECT_GEOMETRY };
  return {
    clipShape,
    ...(shown.clipShapeAdjustments !== undefined ? { clipShapeAdjustments: shown.clipShapeAdjustments } : {}),
  };
}

/** Fields a picture carries from one place to another that its new placeholder decides instead (a copied picture's
 * `source` names the package shape it was copied from, never the placeholder it now fills). */
const OWN_GEOMETRY_FIELDS = ["clipShape", "clipShapeAdjustments", "clipCustomPath", "ownGeometry"];
const PLACED_FIELDS = ["left", "top", "width", "height", "cropRect", "rotation", "flipH", "flipV", "groupId", "groupPath", "source", "sourceOrder"];









export function pictureIntoPlaceholder<T extends BlockRecord>(
  picture: T,
  placeholder: BlockRecord,
  kind: PlaceholderPictureKind,
  ownShape?: Readonly<CopiedPictureShape> | null,
): T | null {
  const frame = placeholderFrame(placeholder);
  if (!frame) return null;
  const geometry = placeholderPictureGeometry(kind, frame, picture.pixelWidth, picture.pixelHeight);
  if (!geometry) return null;
  const kept = Object.fromEntries(
    Object.entries(picture).filter(
      ([key]) => !PLACED_FIELDS.includes(key) && !OWN_GEOMETRY_FIELDS.includes(key),
    ),
  );
  return {
    ...kept,
    ...geometry,
    ...(ownShape?.clipShape !== undefined ? { clipShape: ownShape.clipShape } : {}),
    ...(ownShape?.clipShapeAdjustments !== undefined ? { clipShapeAdjustments: ownShape.clipShapeAdjustments } : {}),
    ...(ownShape?.clipCustomPath !== undefined ? { clipCustomPath: ownShape.clipCustomPath } : {}),
    ...(ownShape?.ownGeometry === OWN_RECT_GEOMETRY ? { ownGeometry: OWN_RECT_GEOMETRY } : {}),
    ...placeholderPictureIdentity(placeholder, kind),
  } as unknown as T;
}
