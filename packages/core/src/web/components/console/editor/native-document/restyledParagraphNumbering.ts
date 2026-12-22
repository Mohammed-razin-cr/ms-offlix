/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The number Word gives an imported paragraph the editor has restyled with a
 * paragraph style that numbers (the Styles gallery's Heading 2 in a document
 * whose Heading 2 is bound to its multilevel list).
 *
 * Word's rule (ECMA-376 Part 1 §17.3.1.19 `numPr`; §17.7.4.17 style
 * inheritance): a paragraph style's `w:pPr/w:numPr` numbers every paragraph
 * of that style, through the `w:basedOn` chain, unless the paragraph's own
 * `w:numPr` says otherwise (`w:numId` 0: no numbering). A paragraph numbered
 * by its style is one item of that numbering instance, counted in document
 * order with every other paragraph of it, so the body list items after it
 * count on from it (Windows Word 16.0.20527, work-I/scratch syn-plain /
 * syn-h2: "1.1 / 1.2 / 1.3" become "1.1" for the restyled paragraph and
 * "1.2 / 1.3 / 1.4" for the items).
 *
 * The save writes such a change as the `w:pStyle` alone (corpus R512-D18
 * E7), so the file numbers the paragraph; the page did not until the file
 * was read again. Only the display changes here: nothing is written to the
 * page. A paragraph is taken only when
 * - it was imported (its source receipt names its anchor) and its style now
 *   differs from the one it was imported in: a paragraph imported in a
 *   numbered style with no number of its own has `w:numId` 0 or an override
 *   the page does not state, and stays as it was;
 * - it holds no numbering of its own (`source.listNumbering`) and is not a
 *   list item's paragraph (a list item states its own numbering);
 * - its style's numbering is one an imported numbered heading of the page
 *   carries (its levels and its count): without one, nothing is guessed.
 * The level is the style's `w:ilvl` (the spec reads the level whose
 * `w:pStyle` links the style; Word writes the two alike, and the page's
 * definitions do not keep the link).
 *
 * `globalThis.__docsRestyledParagraphNumberOff = true`: such a paragraph
 * shows no number until the file is read again, as before (A/B).
 */

import type { Node as ProseMirrorNode } from "@tiptap/pm/model";

export function restyledParagraphNumberOff(): boolean {
  return (globalThis as { __docsRestyledParagraphNumberOff?: boolean }).__docsRestyledParagraphNumberOff === true;
}

type Style = Record<string, unknown>;

/** A paragraph style's numbering through its `basedOn` chain: the first
 *  style of the chain that states a `numPr` decides (numId 0: none). */
export function paragraphStyleNumPr(
  byId: ReadonlyMap<string, Style>,
  styleId: string | null | undefined,
): { numId: number; ilvl: number } | null {
  let style = styleId ? byId.get(styleId) : undefined;
  const seen = new Set<Style>();
  while (style && !seen.has(style)) {
    seen.add(style);
    const own = style.numPr as { numId?: unknown; ilvl?: unknown } | undefined;
    if (own && typeof own === "object" && typeof own.numId === "number") {
      if (!Number.isInteger(own.numId) || own.numId <= 0) return null;
      const ilvl = typeof own.ilvl === "number" && Number.isInteger(own.ilvl) ? own.ilvl : 0;
      return { numId: own.numId, ilvl: Math.min(Math.max(ilvl, 0), 8) };
    }
    style = typeof style.basedOn === "string" ? byId.get(style.basedOn) : undefined;
  }
  return null;
}

/** The page's paragraph styles by id (`doc.attrs.styleDefinitions`). */
export function paragraphStylesById(docAttrs: Record<string, unknown> | null | undefined): Map<string, Style> {
  const definitions = docAttrs?.styleDefinitions as { styles?: unknown } | undefined;
  const styles = Array.isArray(definitions?.styles) ? (definitions.styles as Style[]) : [];
  const byId = new Map<string, Style>();
  for (const style of styles) {
    if (!style || typeof style !== "object" || style.type !== "paragraph" || typeof style.styleId !== "string") continue;
    if (!byId.has(style.styleId)) byId.set(style.styleId, style);
  }
  return byId;
}

const looseName = (value: unknown): string =>
  typeof value === "string" ? value.replace(/\s+/g, "").toLowerCase() : "";

/**
 * Cheap, document-free test: whether `node` may be a restyled imported
 * paragraph (its style id does not read as the style name it was imported
 * in). The exact test is `restyledParagraphListNumbering`.
 */
export function mayBeRestyledNumberedParagraph(node: ProseMirrorNode): boolean {
  if (node.type.name !== "paragraph" && node.type.name !== "heading") return false;
  const styleId = node.attrs?.docxStyleId;
  if (typeof styleId !== "string" || !styleId) return false;
  const source = node.attrs?.source as Record<string, unknown> | null | undefined;
  if (!source || typeof source !== "object" || typeof source.sourceAnchor !== "string") return false;
  if (source.listNumbering != null) return false;
  if (typeof source.styleId === "string") return source.styleId !== styleId;
  return looseName(source.styleName) !== looseName(styleId);
}

interface PageNumberings {
  styles: Map<string, Style>;
  /** numId -> the numbering an imported numbered heading of the page carries. */
  carriers: Map<number, Record<string, unknown>>;
}

const byDoc = new WeakMap<ProseMirrorNode, PageNumberings>();

function pageNumberings(doc: ProseMirrorNode): PageNumberings {
  const known = byDoc.get(doc);
  if (known) return known;
  const carriers = new Map<number, Record<string, unknown>>();
  doc.descendants((node) => {
    if (node.type.name !== "heading") return !node.isTextblock;
    const source = node.attrs?.source as { listNumbering?: unknown } | null | undefined;
    const numbering = source?.listNumbering as Record<string, unknown> | null | undefined;
    if (
      numbering &&
      typeof numbering === "object" &&
      numbering.type === "ordered" &&
      typeof numbering.numId === "number" &&
      numbering.definition &&
      !carriers.has(numbering.numId)
    ) {
      carriers.set(numbering.numId, numbering);
    }
    return false;
  });
  const found = { styles: paragraphStylesById(doc.attrs as Record<string, unknown>), carriers };
  byDoc.set(doc, found);
  return found;
}

/**
 * The numbering (`listNumbering`'s shape, without the counts an import
 * states) Word gives `node`, an imported paragraph restyled with a numbering
 * paragraph style, or null. `parent`: the node holding it (a list item's
 * paragraph is never taken).
 */
export function restyledParagraphListNumbering(
  doc: ProseMirrorNode,
  node: ProseMirrorNode,
  parent: ProseMirrorNode | null | undefined,
): Record<string, unknown> | null {
  if (restyledParagraphNumberOff()) return null;
  if (!mayBeRestyledNumberedParagraph(node)) return null;
  if (parent && (parent.type.name === "listItem" || parent.type.name === "taskItem")) return null;
  const { styles, carriers } = pageNumberings(doc);
  const styleId = node.attrs.docxStyleId as string;
  const source = node.attrs.source as Record<string, unknown>;
  // The style it was imported in: its id when the receipt states it, else
  // the style the receipt names (styles are named once per document).
  let importedId: string | null = typeof source.styleId === "string" ? source.styleId : null;
  if (!importedId && typeof source.styleName === "string") {
    for (const [id, style] of styles) {
      if (style.name === source.styleName) {
        importedId = id;
        break;
      }
    }
  }
  if (!importedId || importedId === styleId) return null;
  const numPr = paragraphStyleNumPr(styles, styleId);
  if (!numPr) return null;
  // Its old style numbered it with this numbering too: the page states no
  // number, so the paragraph's own properties said none (numId 0).
  const before = paragraphStyleNumPr(styles, importedId);
  if (before && before.numId === numPr.numId) return null;
  const carrier = carriers.get(numPr.numId);
  if (!carrier) return null;
  const { type, numId, definition, chain, restartLevels, listChain } = carrier;
  return {
    type,
    numId,
    level: numPr.ilvl,
    definition,
    ...(chain !== undefined ? { chain } : {}),
    ...(restartLevels !== undefined ? { restartLevels } : {}),
    ...(listChain !== undefined ? { listChain } : {}),
    restyled: true,
  };
}

/** Whether a body list's levels draw as `definition`'s (format and text
 *  per level): a list the import gave no chain is taken for the numbering
 *  of the restyled paragraph before it only then. */
export function listDrawsAsNumbering(listDefinition: unknown, definition: unknown): boolean {
  const own = (listDefinition as { levels?: unknown } | null)?.levels;
  const theirs = (definition as { levels?: unknown } | null)?.levels;
  if (!Array.isArray(own) || !Array.isArray(theirs) || !own.length || !theirs.length) return false;
  const count = Math.min(own.length, theirs.length);
  for (let index = 0; index < count; index += 1) {
    const a = own[index] as Record<string, unknown> | null;
    const b = theirs[index] as Record<string, unknown> | null;
    if (!a || !b || a.format !== b.format || a.text !== b.text) return false;
  }
  return true;
}
