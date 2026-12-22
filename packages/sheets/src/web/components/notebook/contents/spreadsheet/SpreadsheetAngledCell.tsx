/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Excel's angled cell, painted: the band (fill and slanted edges) and the
 * turned text's layer. One drawing for the grid, Page Layout and the split
 * panes; the geometry is lib/spreadsheet/angled-cell.
 */
import type { CSSProperties } from "react";
import {
  angledBandStrokes,
  angledCellClipPath,
  type AngledCellBand,
  type AngledCellEdges,
  type AngledTextBox,
} from "../../../../lib/spreadsheet/angled-cell";

// The band's strokes are geometry (lib/spreadsheet/angled-cell), shared with
// the range picture's canvas (lib/spreadsheet/image-export).
export { angledBandStrokes, type AngledBandStroke, type AngledCellEdges } from "../../../../lib/spreadsheet/angled-cell";


export function SpreadsheetAngledBand({
  band,
  width,
  edges,
  scale = 1,
  testId = "spreadsheet-angled-cell",
}: {
  band: AngledCellBand;
  width: number;
  edges: AngledCellEdges;
  /** Line widths scale with the page in Page Layout. */
  scale?: number;
  testId?: string;
}) {
  const strokes = angledBandStrokes(band, width, edges, scale);
  return (
    <svg
      aria-hidden="true"
      data-testid={testId}
      data-angle={band.angle}
      width={band.width}
      height={band.height}
      style={{ position: "absolute", left: band.left, top: 0, overflow: "visible", pointerEvents: "none", zIndex: 1 }}
    >
      {edges.fill ? (
        <polygon points={band.corners.map(([x, y]) => `${x - band.left},${y}`).join(" ")} fill={edges.fill} />
      ) : null}
      {strokes.map((stroke) => (
        <line
          key={stroke.side}
          data-edge={stroke.side}
          x1={stroke.x1 - band.left}
          y1={stroke.y1}
          x2={stroke.x2 - band.left}
          y2={stroke.y2}
          stroke={stroke.color}
          strokeWidth={stroke.width}
          strokeDasharray={stroke.dash}
          strokeLinecap="square"
        />
      ))}
    </svg>
  );
}

/** The layer an angled cell's text is drawn in (the band's box clipped to the
 * band, or the cell's own box clipped to it) and the turned line box. */
export function angledTextLayerCss(
  text: AngledTextBox,
  band: AngledCellBand | null,
): { layer: CSSProperties; text: CSSProperties } {
  return {
    layer: band
      ? { inset: "auto", top: 0, left: band.left, width: band.width, height: band.height, padding: 0, display: "block", overflow: "visible", clipPath: angledCellClipPath(band) }
      : { inset: 0, padding: 0, display: "block", overflow: "hidden" },
    text: {
      position: "absolute",
      left: text.x - (band?.left ?? 0),
      top: text.y,
      width: "max-content",
      maxWidth: "none",
      height: text.lineHeight,
      lineHeight: `${text.lineHeight}px`,
      margin: 0,
      padding: 0,
      overflowX: "visible",
      writingMode: "horizontal-tb",
      transform: `rotate(${text.rotate}deg)`,
      transformOrigin: "0 0",
    },
  };
}
