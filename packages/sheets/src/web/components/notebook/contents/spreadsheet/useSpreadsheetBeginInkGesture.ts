"use client";
/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { EMU_PER_CSS_PIXEL, type SpreadsheetObjectAnchor } from "../../../../lib/spreadsheet/drawing-buttons";
import { useCallback, useRef, useState, type PointerEvent as ReactPointerEvent, type RefObject } from "react";
import { spreadsheetInkWidthPx } from "../../../../lib/spreadsheet/ink-pens";
import { type SpreadsheetRibbonTabId } from "../../../../lib/spreadsheet/SpreadsheetRibbon";
import { type SheetProtectionPermission } from "@mrnote/core/web/lib/spreadsheet/protection.ts";
import { MAX_SPREADSHEET_INK_POINTS, createSpreadsheetInkShapeObject, spreadsheetInkOpacityForTool, type SpreadsheetInkPoint } from "@mrnote/core/web/lib/spreadsheet/shapes.ts";
import { inkPathIdsInLasso } from "@mrnote/core/web/lib/presentation-annotation.ts";
import {
  anchorInkLassoLoop,
  inkLassoUnionBox,
  isInkLassoOverlayTarget,
  type InkLassoAnchoredLoop,
  type InkLassoBox,
} from "@mrnote/core/web/lib/office-ink-lasso-selection.ts";
import { type SpreadsheetObject, type SheetModel } from "./spreadsheetSheetModel";
import { SPREADSHEET_HEADER_WIDTH_PX, SPREADSHEET_HEADER_HEIGHT_PX } from "./spreadsheetGridConstants";
import { type SpreadsheetInkGesture, type SpreadsheetInkInteractionMode } from "./spreadsheetObjectGestures";
import { inkAcceptsPointer } from "@mrnote/core/web/lib/draw-with-touch.ts";
import { type InkHoldRestWait, type InkHeldShape } from "@mrnote/core/web/lib/office-ink-hold-shape.ts";
import { inkCornerDegreesForTool, inkLandedSampleIndexes, inkPressuresVary, inkStrokePathData, inkVariableWidthOutlinePathData } from "@mrnote/core/web/lib/office-ink-smooth.ts";
import { InkLiveCanvas } from "@mrnote/core/web/lib/office-ink-live.ts";
import { appendInkEffectSvg, inkEffectPaint, inkEffectSvgPlan, isInkEffect } from "@mrnote/core/web/lib/office-ink-effects.ts";
import { WetInkBatcher } from "@mrnote/core/web/lib/office-wet-ink.ts";
import { wetInkSvgElement } from "@mrnote/core/web/lib/office-wet-ink-layer.ts";
import { type InkRulerState } from "@mrnote/core/web/lib/office-ink-ruler.ts";
import { inkPointerArbiter } from "@mrnote/core/web/lib/ink-pointer-policy.ts";
import { type OfficeInkCircleOffer } from "@mrnote/core/web/components/office-ribbon/OfficeInkCircleSelect.tsx";
import { MAX_SHEET_OBJECTS, spreadsheetInkPaths, spreadsheetInkToShapeObject, isSpreadsheetLassoObject } from "./spreadsheetObjectContext";
import { type SheetViewMappedCellMutation, type SheetViewMappedDrawingMutation, type SheetViewMappedLineMutation, type SheetViewMappedPageMutation } from "./spreadsheetSheetViews";
import { type DocumentInkPreset } from "@mrnote/core/web/lib/document-ink.ts";
import { type Dispatch, type SetStateAction } from "react";
import { type SpreadsheetInkTool, type SpreadsheetShapeStyle } from "@mrnote/core/web/lib/spreadsheet/shapes.ts";

/** What useSpreadsheetBeginInkGesture reads from SpreadsheetWindow's render scope. */
export interface SpreadsheetBeginInkGestureInputs {
  inkEraserRef: RefObject<"medium" | "stroke" | "small">;
  inkGestureCleanupRef: RefObject<(() => void) | null>;
  inkGestureRef: RefObject<SpreadsheetInkGesture | null>;
  /** The running stroke's canvas over the draw surface (lib/office-ink-live). */
  inkLiveRef: RefObject<InkLiveCanvas | null>;
  /** The Draw tab's Ruler, in the surface's pixels, when shown (lib/office-ink-ruler). */
  inkRulerRef: RefObject<InkRulerState | null>;
  /** The finished strokes not yet in the worksheet (lib/office-wet-ink). */
  inkWetRef: RefObject<WetInkBatcher<SpreadsheetWetStroke> | null>;
  /** Sends the strokes in hand to the others in the room (lib/collab/ink-presence). */
  inkLivePublishRef?: RefObject<(() => void) | null>;
  /** Commit a sheet by id (one the user may have left since drawing on it). */
  replaceSheetById: (sheetId: string, nextSheet: SheetModel) => void;
  inkInteractionModeRef: RefObject<SpreadsheetInkInteractionMode | null>;
  inkPaneOrigin: (stageRect: { left: number; top: number; width: number; height: number; }, clientX: number, clientY: number) => { left: number; top: number; };
  inkPresetRef: RefObject<DocumentInkPreset>;
  /** Ink to Math / Ink to Text: a stroke that landed as ink (not as a fitted shape) joins the writing being read. */
  inkStrokeLandedRef: RefObject<(objectId: string, fitted: boolean) => void>;
  /** A pen tap at a client point: true when it opened the corrections of text Ink to Text made (no dot then). */
  inkCorrectionTapRef: RefObject<(clientX: number, clientY: number) => boolean>;
  inkToShapeRef: RefObject<boolean>;
  liveActiveSheetIndexRef: RefObject<number>;
  liveSheetsRef: RefObject<SheetModel[]>;
  /** The sheet's whole stage, in content pixels. */
  gridStageSize: { readonly totalWidth: number; readonly totalHeight: number };
  replaceActiveSheet: (nextSheet: SheetModel, nextTitle?: string, calculationMutation?: "content" | "coordinate", sheetViewMutation?: SheetViewMappedCellMutation | SheetViewMappedDrawingMutation | SheetViewMappedLineMutation | SheetViewMappedPageMutation, followOnOtherSheets?: (candidate: SheetModel) => SheetModel) => SheetModel[];
  ribbonTab: SpreadsheetRibbonTabId;
  selectedInkIdsRef: RefObject<ReadonlySet<string>>;
  setInkGesturePreview: Dispatch<SetStateAction<readonly SpreadsheetInkPoint[] | null>>;
  setInkMovePreview: Dispatch<SetStateAction<{ dx: number; dy: number; } | null>>;
  setInkPreviewShift: Dispatch<SetStateAction<{ x: number; y: number; }>>;
  sheet: SheetModel;
  sheetInkObjects: (SpreadsheetObject & { type: "shape"; shape: SpreadsheetShapeStyle & { kind: "ink"; inkPoints: string; inkTool: SpreadsheetInkTool; inkOpacity: number; }; anchor: SpreadsheetObjectAnchor & { kind: "absolute"; }; })[];
  sheetObjects: SpreadsheetObject[];
  sheetProtectionAllowsRef: RefObject<(candidate: SheetModel | null | undefined, permission: SheetProtectionPermission) => boolean>;
  writeSelectedInkIds: (ids: ReadonlySet<string>) => void;
  /**
   * Lasso Select's loop, kept relative to the frame around the strokes it
   * took (OfficeInkLassoSelection draws both), or null when it took none.
   */
  writeInkLasso: (lasso: SpreadsheetInkLasso | null) => void;
}

/** What Lasso Select left on a sheet: the strokes it took and its loop. */
export interface SpreadsheetInkLasso {
  readonly sheetId: string;
  readonly ids: ReadonlySet<string>;
  readonly loop: InkLassoAnchoredLoop | null;
}

/** The frame around ink objects, in sheet pixels (their anchors' boxes). */
/**
 * The sheet's objects with the selected strokes moved by (dx, dy) content
 * pixels, kept inside the sheet's [0, max] extent; null when none moves.
 * The lasso's frame and a stroke dragged by its own body move them alike.
 */
export function spreadsheetInkObjectsMoved<T extends SpreadsheetObject>(
  objects: readonly T[],
  ids: ReadonlySet<string>,
  dx: number,
  dy: number,
  maxX = Number.POSITIVE_INFINITY,
  maxY = Number.POSITIVE_INFINITY,
): T[] | null {
  let changed = false;
  const moved = objects.map((object) => {
    if (!ids.has(object.id) || !isSpreadsheetLassoObject(object)) return object;
    const width = Number(object.anchor.widthEmu) / EMU_PER_CSS_PIXEL;
    const height = Number(object.anchor.heightEmu) / EMU_PER_CSS_PIXEL;
    const currentX = Number(object.anchor.xEmu) / EMU_PER_CSS_PIXEL;
    const currentY = Number(object.anchor.yEmu) / EMU_PER_CSS_PIXEL;
    const nextX = Math.max(0, Math.min(maxX - width, currentX + dx));
    const nextY = Math.max(0, Math.min(maxY - height, currentY + dy));
    if (nextX === currentX && nextY === currentY) return object;
    changed = true;
    return {
      ...object,
      anchor: {
        ...object.anchor,
        xEmu: Math.max(0, Math.round(nextX * EMU_PER_CSS_PIXEL)),
        yEmu: Math.max(0, Math.round(nextY * EMU_PER_CSS_PIXEL)),
      },
    };
  });
  return changed ? moved : null;
}

export function spreadsheetInkLassoBox(
  objects: readonly SpreadsheetObject[],
  ids: ReadonlySet<string>,
): InkLassoBox | null {
  return inkLassoUnionBox(
    objects.flatMap((object) => {
      if (!ids.has(object.id) || !isSpreadsheetLassoObject(object)) return [];
      return [
        {
          left: Number(object.anchor.xEmu) / EMU_PER_CSS_PIXEL,
          top: Number(object.anchor.yEmu) / EMU_PER_CSS_PIXEL,
          width: Number(object.anchor.widthEmu) / EMU_PER_CSS_PIXEL,
          height: Number(object.anchor.heightEmu) / EMU_PER_CSS_PIXEL,
        },
      ];
    }),
  );
}

/** Moved verbatim from SpreadsheetWindow (called at the same position, so hook order is unchanged). */
export function useSpreadsheetBeginInkGesture({ inkGestureCleanupRef, inkWetRef, replaceSheetById, inkInteractionModeRef, inkStrokeLandedRef, liveActiveSheetIndexRef, liveSheetsRef, gridStageSize, replaceActiveSheet, ribbonTab, sheet, sheetInkObjects, sheetObjects, sheetProtectionAllowsRef, writeSelectedInkIds, writeInkLasso }: SpreadsheetBeginInkGestureInputs) {
  // Pen Gestures ▸ Circle to Lasso: a pen circle around ink waits wet for
  // its Select chip (OfficeInkCircleSelect, in sheet pixels); tapped, the
  // circle goes and the ink inside is the lasso's selection, else it lands.
  const inkCircleOfferRef = useRef<{
    readonly stroke: SpreadsheetWetStroke;
    readonly sheetId: string;
    readonly loop: readonly SpreadsheetInkPoint[];
    readonly timer: ReturnType<typeof setTimeout>;
  } | null>(null);
  const [inkCircleOffer, setInkCircleOffer] = useState<(OfficeInkCircleOffer & { readonly sheetId: string }) | null>(null);
  const endInkCircleOffer = useCallback((land: boolean) => {
    const offer = inkCircleOfferRef.current;
    if (!offer) return null;
    clearTimeout(offer.timer);
    inkCircleOfferRef.current = null;
    setInkCircleOffer(null);
    if (land) inkWetRef.current?.resume();
    return offer;
  }, [inkWetRef]);
  const takeInkCircleOffer = useCallback(() => {
    const offer = endInkCircleOffer(false);
    // Already landed (the sheet took the batch): it is ink now.
    if (!offer || !inkWetRef.current?.remove((stroke) => stroke === offer.stroke)) return;
    // The writing just before the circle lands first, and is selected once
    // the sheet holds it.
    inkWetRef.current.flush();
    requestAnimationFrame(() => {
      const liveSheet = liveSheetsRef.current[liveActiveSheetIndexRef.current];
      if (!liveSheet || liveSheet.id !== offer.sheetId) return;
      const objects = liveSheet.objects || [];
      const taken = inkPathIdsInLasso(spreadsheetInkPaths(objects), offer.loop);
      writeSelectedInkIds(taken);
      const frame = taken.size > 0 ? spreadsheetInkLassoBox(objects, taken) : null;
      writeInkLasso(frame ? { sheetId: offer.sheetId, ids: taken, loop: anchorInkLassoLoop(offer.loop, frame) } : null);
    });
  }, [endInkCircleOffer, inkWetRef, liveActiveSheetIndexRef, liveSheetsRef, writeInkLasso, writeSelectedInkIds]);
  /**
   * Draw-tab gesture authority over the worksheet stage. Draw and whole-stroke
   * Eraser each enter history once on pointerup; Lasso is session-only until a
   * move/recolour/delete commits one worksheet transaction.
   */
  const beginSpreadsheetInkGesture = useCallback(
    (event: ReactPointerEvent<HTMLDivElement>) => {
      if (event.button !== 0) return;
      // The lasso's command card is portalled out of the surface yet reaches
      // here through React's tree: a press on it (between its commands) is
      // the card's, never a new loop drawn from it.
      if (!(event.target instanceof Node) || !event.currentTarget.contains(event.target)) return;
      // A grip of the lasso's frame scales the strokes it took (its own
      // gesture); the frame's inside moves them, below.
      if (isInkLassoOverlayTarget(event.target) && (event.target as Element).closest("button")) return;
      // The pen down again past a circle's chip: the circle was ink.
      endInkCircleOffer(true);
      // Draw with Touch off, or a pen about: the pen alone inks and a finger
      // pans the sheet (lib/draw-with-touch). The surface is mounted only
      // while a Draw tool is picked.
      if (!inkAcceptsPointer(event, true)) return;
      // A palm, a second finger, a pen over the palm's finger: the shared
      // policy decides (lib/ink-pointer-policy).
      const verdict = inkPointerArbiter.verdict(event.nativeEvent);
      if (verdict === "ignore") return;
      if (verdict === "pinch") {
        inkGestureCleanupRef.current?.();
        return;
      }
      if (verdict === "replace") inkGestureCleanupRef.current?.();
      const mode = inkInteractionModeRef.current;
      // The eraser and the lasso measure the sheet's strokes: the wet ones
      // land first, and the gesture reads the objects as they then are.
      if (mode && mode !== "draw") inkWetRef.current?.flush();
      {
        return;
      }
    },
    [
      endInkCircleOffer,
      gridStageSize.totalHeight,
      gridStageSize.totalWidth,
      replaceActiveSheet,
      ribbonTab,
      sheet,
      sheetInkObjects.length,
      sheetObjects,
      writeInkLasso,
      writeSelectedInkIds,
    ],
  );
  /**
   * The wet strokes land: each becomes an ink object (or, with Ink to Shape
   * on, the shape it plainly is) on the sheet it was drawn on, all of one
   * sheet in one commit and one Undo step. A sheet the user has since left
   * takes its strokes by id.
   */
  const landSpreadsheetWetInk = useCallback(
    (strokes: readonly SpreadsheetWetStroke[]) => {
      const bySheet = new Map<string, SpreadsheetWetStroke[]>();
      for (const wet of strokes) {
        const group = bySheet.get(wet.sheetId);
        if (group) group.push(wet);
        else bySheet.set(wet.sheetId, [wet]);
      }
      for (const [sheetId, group] of bySheet) {
        const liveSheets = liveSheetsRef.current;
        const liveSheet = liveSheets.find((candidate) => candidate.id === sheetId);
        if (!liveSheet || !sheetProtectionAllowsRef.current(liveSheet, "editObjects")) continue;
        const liveObjects = liveSheet.objects || [];
        const landed: { object: SpreadsheetObject; fitted: boolean }[] = [];
        for (const wet of group) {
          if (liveObjects.length + landed.length >= MAX_SHEET_OBJECTS) break;
          // XLS-A032: with Ink to Shape on, a stroke that plainly is a shape
          // lands as that shape; anything else stays ink.
          const fitted = wet.toShape ? spreadsheetInkToShapeObject(wet.points, wet.preset, { held: wet.held }) : null;
          // The samples one ink object holds, every tip and turn kept
          // (inkLandedSampleIndexes; cutting at the limit dropped a long
          // stroke's end); its times with them.
          const kept = fitted ? [] : inkLandedSampleIndexes(wet.points, 0.2, MAX_SPREADSHEET_INK_POINTS);
          const inkObject =
            fitted ??
            createSpreadsheetInkShapeObject({
              points: kept.map((index) => wet.points[index]!),
              tool: wet.preset.tool,
              color: wet.preset.color,
              width: spreadsheetInkWidthPx(wet.preset.widthPt),
              effect: wet.preset.effect,
              times: wet.times ? kept.map((index) => wet.times![index]!) : wet.times,
            });
          if (inkObject) landed.push({ object: inkObject as unknown as SpreadsheetObject, fitted: fitted !== null });
        }
        if (landed.length === 0) continue;
        const nextSheet = { ...liveSheet, objects: [...liveObjects, ...landed.map((entry) => entry.object)] };
        if (liveSheet === liveSheets[liveActiveSheetIndexRef.current]) replaceActiveSheet(nextSheet);
        else replaceSheetById(sheetId, nextSheet);
        // Ink to Math / Ink to Text: the strokes join the writing being read.
        for (const entry of landed) {
          if (!entry.fitted) inkStrokeLandedRef.current(entry.object.id, false);
        }
      }
    },
    [replaceActiveSheet, replaceSheetById],
  );
  return {
    beginSpreadsheetInkGesture,
    landSpreadsheetWetInk,
    inkCircleOffer: null,
    takeInkCircleOffer,
  };
}

/** A finished stroke the worksheet has not taken yet (lib/office-wet-ink). */
export interface SpreadsheetWetStroke {
  readonly sheetId: string;
  /** Grid pixels (header offsets included), in drawing order. */
  readonly points: readonly SpreadsheetInkPoint[];
  readonly times: readonly number[];
  readonly preset: DocumentInkPreset;
  /** The frozen pane's offset the stroke is drawn with (`inkPreviewShift`). */
  readonly paneShift: { readonly x: number; readonly y: number };
  readonly toShape: boolean;
  /** Drawn and held: `points` are the clean shape it snapped to, landing as that shape. */
  readonly held?: boolean;
}

/**
 * One wet stroke as the draw surface shows it (lib/office-wet-ink-layer):
 * painted once, when the pen lifts, in the grid's pixels past the headers.
 */
let spreadsheetWetEffectSerial = 0;

export function paintSpreadsheetWetStroke(stroke: SpreadsheetWetStroke, ownerDocument: Document): Element {
  const group = wetInkSvgElement(ownerDocument, "g", {
    transform:
      stroke.paneShift.x || stroke.paneShift.y ? `translate(${stroke.paneShift.x} ${stroke.paneShift.y})` : null,
  });
  const corner = inkCornerDegreesForTool(stroke.preset.tool);
  if (stroke.preset.tool === "pen" && stroke.preset.effect && isInkEffect(stroke.preset.effect)) {
    // A pen's effect: its layers, as the landed stroke paints them
    // (lib/office-ink-effects).
    spreadsheetWetEffectSerial += 1;
    const defs = wetInkSvgElement(ownerDocument, "defs", {});
    group.append(defs);
    const points = stroke.points.map((point) => ({
      x: point.x - SPREADSHEET_HEADER_WIDTH_PX,
      y: point.y - SPREADSHEET_HEADER_HEIGHT_PX,
      ...(point.p !== undefined ? { p: point.p } : {}),
    }));
    const plan = inkEffectSvgPlan(
      inkEffectPaint(stroke.preset.effect),
      {
        points,
        widthPx: spreadsheetInkWidthPx(stroke.preset.widthPt),
        // Pressure off leaves no pressures; a pen type's own (a fountain
        // nib's) are drawn.
        pressured: inkPressuresVary(points.map((point) => point.p)),
        corner,
      },
      `spreadsheet-wet-ink-effect-${spreadsheetWetEffectSerial}`,
    );
    appendInkEffectSvg(ownerDocument, group, defs, plan, {}, { "data-testid": "spreadsheet-draw-wet-stroke" });
    return group;
  }
  if (stroke.preset.tool !== "highlighter" && inkPressuresVary(stroke.points.map((point) => point.p))) {
    group.append(
      wetInkSvgElement(ownerDocument, "path", {
        "data-testid": "spreadsheet-draw-wet-stroke",
        "data-ink-pressure": "true",
        d: inkVariableWidthOutlinePathData(
          stroke.points.map((point) => ({
            x: point.x - SPREADSHEET_HEADER_WIDTH_PX,
            y: point.y - SPREADSHEET_HEADER_HEIGHT_PX,
            p: point.p,
          })),
          spreadsheetInkWidthPx(stroke.preset.widthPt),
          { corner },
        ),
        fill: stroke.preset.color,
        "fill-opacity": spreadsheetInkOpacityForTool(stroke.preset.tool),
        stroke: "none",
      }),
    );
    return group;
  }
  const path = wetInkSvgElement(ownerDocument, "path", {
    "data-testid": "spreadsheet-draw-wet-stroke",
    d: inkStrokePathData(
      stroke.points.map((point) => ({
        x: point.x - SPREADSHEET_HEADER_WIDTH_PX,
        y: point.y - SPREADSHEET_HEADER_HEIGHT_PX,
      })),
      { corner },
    ),
    fill: "none",
    stroke: stroke.preset.color,
    "stroke-width": spreadsheetInkWidthPx(stroke.preset.widthPt),
    "stroke-opacity": spreadsheetInkOpacityForTool(stroke.preset.tool),
    "stroke-linecap": "round",
    "stroke-linejoin": "round",
    "vector-effect": "non-scaling-stroke",
  });
  if (stroke.preset.tool === "highlighter") path.style.mixBlendMode = "multiply";
  group.append(path);
  return group;
}
