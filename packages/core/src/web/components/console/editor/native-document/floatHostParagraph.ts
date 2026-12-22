/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The host paragraph of a floating object, read from its source anchor. Pure:
 * the paged layout's modules (pictureFloat, and through it the contextual
 * spacing a page cut reads) reach it without floatingTextBoxLayout, which
 * brings the text box's editing chrome and the Office ribbon's UI with it
 * (long-flow-roundtrip's fresh native ESM load: no reverse dependency).
 */

/**
 * The source anchor of the paragraph a floating object is anchored in.
 *
 * `…#p[2]/shape[0]`, `…#p[2]/group[0]`, `…#p[2]/vml[0]`, `…#p[2]/image[0]`
 * and `…#p[2]/txbxframe[1]` all hang off `…#p[2]`: Word measures a
 * `paragraph`/`line` origin from THAT paragraph, wherever the object's own
 * node ended up in the editor's block order. `vml` is the name a VML shape
 * standing on the page carries, and leaving it out gave every one of them the
 * fallback instead of its own host paragraph; `image` is an anchored picture.
 * `diagram` is a floating SmartArt the page keeps as a preserved drawing:
 * without its host a Top and Bottom diagram 0.2" below its paragraph was
 * measured from the paragraph's bottom, 12 pt below Word's place (Word
 * 16.86, wps-position-parity S04: 158.4 pt; `liftShapeBandToItsParagraphTop`).
 */
export function floatHostParagraphAnchor(source: unknown): string | null {
  // Moved onto another paragraph in the editor (floatReanchor): the
  // paragraph it is anchored to now, as Word's anchor follows a moved object.
  const moved = source && typeof source === "object" ? (source as Record<string, unknown>).hostAnchor : null;
  if (typeof moved === "string" && /#(?:.+\/)?p\[\d+\]$/.test(moved)) return moved;
  const anchor =
    source && typeof source === "object"
      ? (source as Record<string, unknown>).sourceAnchor
      : typeof source === "string"
        ? source
        : null;
  if (typeof anchor !== "string") return null;
  const match = /^(.+#(?:.+\/)?p\[\d+\])\/(?:shape|group|vml|image|txbxframe|chart|diagram)\[\d+\]$/.exec(anchor);
  return match ? match[1] : null;
}
