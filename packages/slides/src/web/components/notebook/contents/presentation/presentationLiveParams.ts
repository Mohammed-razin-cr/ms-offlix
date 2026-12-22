"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A slide object's inner values as another member drags them (lib/collab/
 * live-transform): a picture's crop, a shape's yellow adjust handles, a
 * table's column or row border. The object's frame does not move in these
 * gestures, so they travel beside it on the deck's stream as objects of their
 * own, in the same `ppt:<page>:<slide>` surface:
 *
 * - `crop:<block>`: the kept region of the source picture (CropRect, source
 *   fractions) times {@link CROP_UNITS}: x, y its origin, w, h its size.
 * - `adj:<block>:<name>`: one adjust value, in x (DrawingML's own units).
 * - `tcol:<block>:<index>` / `trow:<block>:<index>`: the column's width or
 *   the row's height (slide CSS px), in w.
 *
 * Each is eased by the shared store like a frame. A desk that does not know
 * an id draws nothing for it (no block is named so). The commit on release is
 * unchanged and stays the truth: the end carries the values the commit left,
 * and the receiving block reports the document's values as its committed
 * frame, so the stream lets go as soon as the document reaches it.
 */

import { useEffect, useMemo } from "react";

import type { PresentationBlock } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import {
  noteCommittedTransform,
  useLiveTransform,
  useLiveTransformGroup,
  type LiveTransformObject,
} from "@mrnote/core/web/lib/collab/live-transform.ts";
import { IDENTITY_CROP, normalizeSignedCropRect, type CropRect } from "@mrnote/core/web/lib/presentation-crop-group.ts";

/** Crop fractions per wire unit (the store steps in halves of a unit). */
export const CROP_UNITS = 10_000;

const CROP_PREFIX = "crop:";
const ADJUST_PREFIX = "adj:";
const COLUMN_PREFIX = "tcol:";
const ROW_PREFIX = "trow:";

export interface PresentationParamPreviews {
  readonly crop: { readonly blockId: string; readonly crop: CropRect } | null;
  readonly adjust: { readonly blockId: string; readonly adjustments: Record<string, number> } | null;
  readonly axis: { readonly blockId: string; readonly axis: "col" | "row"; readonly index: number; readonly size: number } | null;
}

const cropObject = (blockId: string, crop: CropRect): LiveTransformObject => ({
  id: `${CROP_PREFIX}${blockId}`,
  x: crop.x * CROP_UNITS,
  y: crop.y * CROP_UNITS,
  w: crop.w * CROP_UNITS,
  h: crop.h * CROP_UNITS,
});

const adjustObjects = (blockId: string, adjustments: Record<string, number>): LiveTransformObject[] =>
  Object.entries(adjustments)
    .filter(([, value]) => Number.isFinite(value))
    .map(([name, value]) => ({ id: `${ADJUST_PREFIX}${blockId}:${name}`, x: value, y: 0, w: 0, h: 0 }));

const axisObject = (blockId: string, axis: "col" | "row", index: number, size: number): LiveTransformObject => ({
  id: `${axis === "col" ? COLUMN_PREFIX : ROW_PREFIX}${blockId}:${index}`,
  x: 0,
  y: 0,
  w: size,
  h: 0,
});

/** The inner values this desk's gesture has in hand, as the canvas draws them. */
export function presentationLiveParamObjects(
  blocks: readonly PresentationBlock[],
  previews: PresentationParamPreviews,
): LiveTransformObject[] {
  const ids = new Set(blocks.map((block) => block.id));
  const objects: LiveTransformObject[] = [];
  const { crop, adjust, axis } = previews;
  if (crop && ids.has(crop.blockId)) objects.push(cropObject(crop.blockId, crop.crop));
  if (adjust && ids.has(adjust.blockId)) objects.push(...adjustObjects(adjust.blockId, adjust.adjustments));
  if (axis && ids.has(axis.blockId) && Number.isFinite(axis.size)) {
    objects.push(axisObject(axis.blockId, axis.axis, axis.index, axis.size));
  }
  return objects;
}

function blockCrop(block: PresentationBlock): CropRect {
  return normalizeSignedCropRect((block as { cropRect?: unknown }).cropRect) ?? IDENTITY_CROP;
}

function blockAdjustments(block: PresentationBlock): Record<string, number> {
  const adjustments = (block as { adjustments?: unknown }).adjustments;
  return adjustments && typeof adjustments === "object" ? (adjustments as Record<string, number>) : {};
}

function blockAxisSize(block: PresentationBlock, axis: "col" | "row", index: number): number | null {
  const sizes = (block as { colWidths?: unknown; rowHeights?: unknown })[axis === "col" ? "colWidths" : "rowHeights"];
  const size = Array.isArray(sizes) ? sizes[index] : null;
  return typeof size === "number" && Number.isFinite(size) ? size : null;
}

/**
 * The document's values for these param ids (what a gesture settled on).
 * Ids that are not params, or whose block is gone, are left out.
 */
export function presentationSettledParamObjects(
  blocks: readonly PresentationBlock[],
  ids: readonly string[],
): LiveTransformObject[] {
  const byId = new Map(blocks.map((block) => [block.id, block] as const));
  const settled: LiveTransformObject[] = [];
  for (const id of ids) {
    if (id.startsWith(CROP_PREFIX)) {
      const block = byId.get(id.slice(CROP_PREFIX.length));
      if (block) settled.push(cropObject(block.id, blockCrop(block)));
      continue;
    }
    if (id.startsWith(ADJUST_PREFIX)) {
      const rest = id.slice(ADJUST_PREFIX.length);
      const at = rest.lastIndexOf(":");
      const block = at > 0 ? byId.get(rest.slice(0, at)) : undefined;
      const value = block ? blockAdjustments(block)[rest.slice(at + 1)] : undefined;
      if (block && typeof value === "number" && Number.isFinite(value)) {
        settled.push({ id, x: value, y: 0, w: 0, h: 0 });
      }
      continue;
    }
    const axis = id.startsWith(COLUMN_PREFIX) ? "col" : id.startsWith(ROW_PREFIX) ? "row" : null;
    if (axis) {
      const rest = id.slice((axis === "col" ? COLUMN_PREFIX : ROW_PREFIX).length);
      const at = rest.lastIndexOf(":");
      const block = at > 0 ? byId.get(rest.slice(0, at)) : undefined;
      const index = Number(rest.slice(at + 1));
      const size = block && Number.isInteger(index) ? blockAxisSize(block, axis, index) : null;
      if (block && size !== null) settled.push(axisObject(block.id, axis, index, size));
    }
  }
  return settled;
}

export interface PresentationLiveParams {
  readonly crop: { readonly blockId: string; readonly crop: CropRect } | null;
  readonly adjust: { readonly blockId: string; readonly adjustments: Record<string, number> } | null;
  readonly axis: { readonly blockId: string; readonly axis: "col" | "row"; readonly index: number; readonly size: number } | null;
}

const NO_PARAMS: PresentationLiveParams = { crop: null, adjust: null, axis: null };

/**
 * Another member's hand on this block's inner values, for the block to draw
 * in place of its own (the desk's own previews still win where it has one).
 * `surface` null: nothing streams here (a preview, a show).
 */
export function usePresentationLiveParams(
  surface: string | null,
  block: PresentationBlock,
): PresentationLiveParams {
  const id = block.id;
  const kind = block.type;
  const cropSurface = kind === "image" || kind === "shape" ? surface : null;
  const crop = useLiveTransform(cropSurface, `${CROP_PREFIX}${id}`);
  const adjust = useLiveTransformGroup(kind === "shape" ? surface : null, `${ADJUST_PREFIX}${id}:`);
  const columns = useLiveTransformGroup(kind === "table" ? surface : null, `${COLUMN_PREFIX}${id}:`);
  const rows = useLiveTransformGroup(kind === "table" ? surface : null, `${ROW_PREFIX}${id}:`);

  // The document's values, so a stream that ended lets go once they arrive.
  const committedCrop = cropSurface ? blockCrop(block) : null;
  const cx = committedCrop?.x;
  const cy = committedCrop?.y;
  const cw = committedCrop?.w;
  const ch = committedCrop?.h;
  useEffect(() => {
    if (!cropSurface || cx === undefined || cy === undefined || cw === undefined || ch === undefined) return;
    noteCommittedTransform(cropSurface, `${CROP_PREFIX}${id}`, {
      x: cx * CROP_UNITS,
      y: cy * CROP_UNITS,
      w: cw * CROP_UNITS,
      h: ch * CROP_UNITS,
      r: 0,
    });
  }, [cropSurface, id, cx, cy, cw, ch]);
  const adjustments = kind === "shape" ? blockAdjustments(block) : null;
  useEffect(() => {
    if (!surface || !adjustments) return;
    for (const name of adjust.keys()) {
      const value = adjustments[name];
      if (typeof value === "number" && Number.isFinite(value)) {
        noteCommittedTransform(surface, `${ADJUST_PREFIX}${id}:${name}`, { x: value, y: 0, w: 0, h: 0, r: 0 });
      }
    }
  }, [surface, id, adjust, adjustments]);
  useEffect(() => {
    if (!surface || kind !== "table") return;
    for (const [axis, group, prefix] of [
      ["col", columns, COLUMN_PREFIX],
      ["row", rows, ROW_PREFIX],
    ] as const) {
      for (const index of group.keys()) {
        const size = blockAxisSize(block, axis, Number(index));
        if (size !== null) noteCommittedTransform(surface, `${prefix}${id}:${index}`, { x: 0, y: 0, w: size, h: 0, r: 0 });
      }
    }
  }, [surface, id, kind, block, columns, rows]);

  return useMemo<PresentationLiveParams>(() => {
    if (!crop && adjust.size === 0 && columns.size === 0 && rows.size === 0) return NO_PARAMS;
    let adjusted: Record<string, number> | null = null;
    for (const [name, frame] of adjust) {
      adjusted ??= { ...(adjustments ?? {}) };
      adjusted[name] = Math.round(frame.x);
    }
    // One border is in hand at a time; the first one streamed.
    const firstAxis = (() => {
      for (const [axis, group] of [
        ["col", columns],
        ["row", rows],
      ] as const) {
        for (const [index, frame] of group) {
          const at = Number(index);
          if (Number.isInteger(at) && at >= 0) return { blockId: id, axis, index: at, size: frame.w };
        }
      }
      return null;
    })();
    return {
      crop: crop
        ? { blockId: id, crop: { x: crop.x / CROP_UNITS, y: crop.y / CROP_UNITS, w: crop.w / CROP_UNITS, h: crop.h / CROP_UNITS } }
        : null,
      adjust: adjusted ? { blockId: id, adjustments: adjusted } : null,
      axis: firstAxis,
    };
    // `adjustments` is read from `block`, which changes with it.
  }, [crop, adjust, columns, rows, id, adjustments]);
}
