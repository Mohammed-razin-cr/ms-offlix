/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A table's size as its frame is set: the least height each row's words need
 * and the frame, columns and rows scaled together by a drag of the table's
 * handle -- or by the Size command, which runs where there is no canvas (the
 * editor-command host, the API's engine).
 *
 * Moved verbatim out of `table-canvas-layout.tsx`, which re-exports it. Keep
 * this module free of React and CSS.
 */

import type { PresentationTableBlock, PresentationTableCell } from "@mrnote/core/web/components/console/editor/native-document/documentCommands.ts";
import { CSS_PX_PER_POINT } from "@mrnote/core/web/lib/presentation/text-units.ts";
import { estimateWrappedLineCount } from "@mrnote/core/web/lib/presentation-autofit.ts";
import { geometryNumber } from "@mrnote/core/web/lib/presentation-block-reads.ts";
import { cellCharacterRuns } from "@mrnote/core/web/lib/presentation-cell-rich-text.ts";
import type { BlockGeometry } from "@mrnote/core/web/lib/presentation-drag.ts";
import { PRESENTATION_GEOMETRY_MAX_EMU } from "@mrnote/core/web/lib/presentation-geometry-limit.ts";
import { logicalCellPositions, tableLogicalWidth } from "@mrnote/core/web/lib/presentation-table-merge.ts";
import {
  DEFAULT_DISTRIBUTE_AXIS_PX,
  MIN_TABLE_AXIS_PX,
  TABLE_FRAME_EMU_PER_CM,
  TABLE_FRAME_EMU_PER_CSS_PX,
  materializedAxisSizeAt,
  resizeTableFrame,
} from "@mrnote/core/web/lib/presentation-table-size.ts";
import { normalizeCellStyle } from "@mrnote/core/web/lib/presentation-table-style.ts";

const MAX_PRESENTATION_GEOMETRY_EMU = PRESENTATION_GEOMETRY_MAX_EMU;

/** `clampNumber` of selection-geometry, without the SmartArt code that module loads. */
const clampNumber = (value: number, min: number, max: number) => Math.min(Math.max(value, min), max);

const MIN_TABLE_CANVAS_ROW_PX = 46;

const TABLE_CELL_FALLBACK_VERTICAL_MARGIN_PX = 6;

const TABLE_CELL_FALLBACK_HORIZONTAL_MARGIN_PX = 10;

const TABLE_CELL_LINE_HEIGHT = 1.5;

const TABLE_FRAME_EMU_PER_CENTIMETRE_HUNDREDTH =
  TABLE_FRAME_EMU_PER_CM / 100;

function tableCellAverageGlyphAdvanceEm(text: string): number {
  const characters = Array.from(text);
  if (characters.length === 0) return 0.52;
  const total = characters.reduce((width, character) => {
    const codePoint = character.codePointAt(0) ?? 0;
    return width + (codePoint > 0xff ? 1 : 0.52);
  }, 0);
  return total / characters.length;
}

/**
 * The largest size a cell's text is drawn at, in CSS px: the cell's own
 * size, or a larger one some of its characters state. A row can be no lower
 * than its tallest characters, whichever way their size was set; measured by
 * the cell's size alone, a table shrank past a 48 pt word set on the
 * characters and its bottom grips sat inside the cell (PPT-B324).
 */
function tableCellDrawnFontSizePx(
  cell: PresentationTableCell,
  cellFontSizePt: number | null,
): number {
  let largest = cellFontSizePt === null ? 16 : cellFontSizePt * CSS_PX_PER_POINT;
  for (const run of cellCharacterRuns(String(cell.text ?? ""), (cell as { runs?: unknown }).runs)) {
    const size = run.style?.fontSize;
    // A paragraph break's own size (an empty paragraph's end mark, readings
    // row 807) is that one line's, not every line's: the drawn cell stands it.
    if (run.text && !/^\n+$/.test(run.text) && typeof size === "number" && Number.isFinite(size) && size > largest) largest = size;
  }
  return largest;
}

/** Every line the cell's text takes, however many: the table's frame cannot
 * be shorter than its content (PPT-B416; an editor's eight-row cap here let
 * a ninth line hang below the frame). */
function tableCellVisualLineCount(
  block: PresentationTableBlock,
  rowIndex: number,
  cellIndex: number,
  /** The table's merge grid, worked out once for all its cells. */
  grid: { columnCount: number; positions: ReturnType<typeof logicalCellPositions> } = {
    columnCount: tableLogicalWidth(block.rows),
    positions: logicalCellPositions(block.rows),
  },
): number {
  const cell = block.rows[rowIndex]?.[cellIndex];
  if (!cell) return 1;
  const style = normalizeCellStyle(cell);
  const explicitLines = Math.max(
    1,
    // A paragraph (Enter) or a line break inside one (Shift+Enter, `\v`).
    String(cell.text ?? "").split(/\r?\n|\v/).length,
  );
  if (style.textDirection !== "horizontal") {
    return explicitLines;
  }

  const { columnCount } = grid;
  const position = grid.positions[rowIndex]?.[cellIndex];
  if (!position || columnCount <= 0) {
    return explicitLines;
  }
  const frameWidthPx =
    (geometryNumber(block, "width") ??
      columnCount * DEFAULT_DISTRIBUTE_AXIS_PX * TABLE_FRAME_EMU_PER_CSS_PX) /
    TABLE_FRAME_EMU_PER_CSS_PX;
  const columnSpan = Math.max(1, Math.floor(Number(cell.colspan) || 1));
  let cellWidthPx = 0;
  for (let offset = 0; offset < columnSpan; offset += 1) {
    const columnIndex = position.col + offset;
    if (columnIndex >= columnCount) break;
    cellWidthPx +=
      materializedAxisSizeAt(
        block.colWidths,
        columnCount,
        columnIndex,
        frameWidthPx,
      ) ?? frameWidthPx / columnCount;
  }
  const marginLeft =
    style.marginLeft ?? TABLE_CELL_FALLBACK_HORIZONTAL_MARGIN_PX;
  const marginRight =
    style.marginRight ?? TABLE_CELL_FALLBACK_HORIZONTAL_MARGIN_PX;
  const contentWidthPx = Math.max(1, cellWidthPx - marginLeft - marginRight);
  const fontSizePx = tableCellDrawnFontSizePx(cell, style.fontSize);
  return Math.max(
    explicitLines,
    estimateWrappedLineCount(
      String(cell.text ?? ""),
      contentWidthPx,
      fontSizePx,
      tableCellAverageGlyphAdvanceEm(String(cell.text ?? "")),
    ),
  );
}

export function tableRowMinimumHeightsPx(
  block: PresentationTableBlock,
): number[] {
  const minima = Array.from(
    { length: block.rows.length },
    () => MIN_TABLE_CANVAS_ROW_PX,
  );
  const positions = logicalCellPositions(block.rows);
  const grid = { columnCount: tableLogicalWidth(block.rows), positions };
  for (let rowIndex = 0; rowIndex < block.rows.length; rowIndex += 1) {
    for (
      let cellIndex = 0;
      cellIndex < block.rows[rowIndex].length;
      cellIndex += 1
    ) {
      const cell = block.rows[rowIndex][cellIndex];
      const position = positions[rowIndex]?.[cellIndex];
      if (!position) continue;
      const style = normalizeCellStyle(cell);
      const fontSizePx = tableCellDrawnFontSizePx(cell, style.fontSize);
      const lineHeightPx = fontSizePx * TABLE_CELL_LINE_HEIGHT;
      const lineCount = tableCellVisualLineCount(
        block,
        rowIndex,
        cellIndex,
        grid,
      );
      const marginTop =
        style.marginTop ?? TABLE_CELL_FALLBACK_VERTICAL_MARGIN_PX;
      const marginBottom =
        style.marginBottom ?? TABLE_CELL_FALLBACK_VERTICAL_MARGIN_PX;
      const rowSpan = Math.max(1, Math.floor(Number(cell.rowspan) || 1));
      const requiredPerRow =
        (lineHeightPx * lineCount + marginTop + marginBottom) / rowSpan;
      for (let offset = 0; offset < rowSpan; offset += 1) {
        const logicalRow = position.row + offset;
        if (logicalRow >= minima.length) break;
        minima[logicalRow] = Math.max(minima[logicalRow], requiredPerRow);
      }
    }
  }
  return minima.map((height) => Math.ceil(height * 10) / 10);
}

/**
 * A whole-table handle changes the native frame AND its DrawingML grid. The
 * generic block gesture previously changed only width/height, leaving the old
 * row/column sizes behind a smaller clipped frame. Preserve the dragged edge,
 * scale only axes that changed, and keep the frame large enough for the fixed
 * cell editor baseline so content cannot be covered by its own selection box.
 */
export function tableWithScaledGestureGeometry(
  block: PresentationTableBlock,
  requested: BlockGeometry,
): PresentationTableBlock {
  const currentLeft = geometryNumber(block, "left") ?? requested.left;
  const currentTop = geometryNumber(block, "top") ?? requested.top;
  const currentWidth = geometryNumber(block, "width") ?? requested.width;
  const currentHeight = geometryNumber(block, "height") ?? requested.height;
  const widthChanged = Math.round(requested.width) !== Math.round(currentWidth);
  const heightChanged =
    Math.round(requested.height) !== Math.round(currentHeight);
  const minimumWidth = Math.max(
    1,
    tableLogicalWidth(block.rows) *
      MIN_TABLE_AXIS_PX *
      TABLE_FRAME_EMU_PER_CSS_PX,
  );
  const width = clampNumber(
    Math.round(
      widthChanged
        ? Math.max(requested.width, minimumWidth)
        : requested.width,
    ),
    1,
    MAX_PRESENTATION_GEOMETRY_EMU,
  );
  let resized = block;
  if (widthChanged) {
    resized = resizeTableFrame(
      resized,
      "width",
      width / TABLE_FRAME_EMU_PER_CM,
    );
  }
  const minimumHeight = Math.max(
    1,
    Math.ceil(
      (tableRowMinimumHeightsPx(resized).reduce(
        (total, rowHeight) => total + rowHeight,
        0,
      ) *
        TABLE_FRAME_EMU_PER_CSS_PX) /
        TABLE_FRAME_EMU_PER_CENTIMETRE_HUNDREDTH,
    ) * TABLE_FRAME_EMU_PER_CENTIMETRE_HUNDREDTH,
  );
  const height = clampNumber(
    Math.round(
      heightChanged || widthChanged
        ? Math.max(requested.height, minimumHeight)
        : requested.height,
    ),
    1,
    MAX_PRESENTATION_GEOMETRY_EMU,
  );
  const requestedRight = requested.left + requested.width;
  const requestedBottom = requested.top + requested.height;
  const left = clampNumber(
    Math.round(
      widthChanged && requested.left !== currentLeft
        ? requestedRight - width
        : requested.left,
    ),
    -MAX_PRESENTATION_GEOMETRY_EMU,
    MAX_PRESENTATION_GEOMETRY_EMU,
  );
  const top = clampNumber(
    Math.round(
      heightChanged && requested.top !== currentTop
        ? requestedBottom - height
        : requested.top,
    ),
    -MAX_PRESENTATION_GEOMETRY_EMU,
    MAX_PRESENTATION_GEOMETRY_EMU,
  );
  if (heightChanged) {
    resized = resizeTableFrame(
      resized,
      "height",
      height / TABLE_FRAME_EMU_PER_CM,
    );
  }
  return { ...resized, left, top, width, height };
}
