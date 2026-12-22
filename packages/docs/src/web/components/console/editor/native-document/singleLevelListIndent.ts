/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Word's Increase / Decrease Indent in a list numbered from a `singleLevel`
 * definition (reading 587).
 *
 * Measured in Word 16 (truth rr95-single-indent, -2, -3: Home > Increase /
 * Decrease Indent on a singleLevel bullet list's items, the saved
 * document.xml read back): a singleLevel numbering has no level below the
 * first to go to, and Word does not nest the item --
 *   - `w:ilvl` and `w:numId` never change, the numbering definition neither;
 *   - the paragraph's own `w:ind w:left` moves so its marker (left less the
 *     level's hanging) stands at the next / previous default tab stop
 *     (settings.xml `w:defaultTabStop`, 720 twips by default): 720 -> 1080,
 *     then 1800; the level's own marker position is one of those stops, so
 *     out from 1080 is the level's own indent again, with the direct
 *     `w:ind` removed (the save, patchback
 *     `_drop_single_level_item_left_at_its_level`);
 *   - out from the level's own position takes the marker to 0 (left 360),
 *     and no further: the item never leaves the list;
 *   - the first item moves alone, as every other (no whole-list move).
 * Tab / Shift+Tab at the start of an item do the same (listLevelCommands).
 *
 * A list is known by its root: the bullet list stating its numbering
 * (reading 572; a deeper level read as a bullet list nested in it, reading
 * 588, belongs to it), any paragraph of whose own items carries the receipt
 * `source.numberingSingleLevel` (a paragraph split off since carries no
 * source at all, blockIds.ts). Lists without it -- a page read before 587,
 * a list typed on the page, 572 off -- keep the level change.
 * A numbered list does the same (truth rr97-missing-levels-2 ds-in / ds1-out,
 * Word 16: Increase Indent on an item of a singleLevel decimal list writes
 * w:ind w:left 1080, Decrease Indent on its ilvl-1 item 360, w:ilvl and
 * w:numId kept). Reading 589 reads every level of such a numbering as an item
 * of the list itself, so its root is the ordered list the item is in; its
 * level's positions come from the definition it states, else from the
 * numbering layout an item's paragraph carries (levelLeftTwips / Hanging).
 * `globalThis.__docsSingleLevelIndentOff = true` restores it everywhere.
 */

import type { Node as PmNode } from "@tiptap/pm/model";
import type { EditorState, Transaction } from "@tiptap/pm/state";

import { readDocumentNumberingLayout } from "@mrnote/core/web/components/console/editor/native-document/documentNumberingLayout.ts";
import { ownBulletListDefinition } from "@mrnote/core/web/components/console/editor/native-document/listDefinitionMarkers.ts";
import { MAX_LIST_POSITION_PT, normalizeListDefinition } from "@mrnote/core/web/components/console/editor/native-document/listLevelDefinition.ts";
import { normalizeWordDocumentSettings } from "@mrnote/core/web/components/console/editor/native-document/wordDocumentSettings.ts";

const EPSILON_PT = 0.01;

function singleLevelIndentOff(): boolean {
  return (globalThis as { __docsSingleLevelIndentOff?: unknown }).__docsSingleLevelIndentOff === true;
}

/** Whether a paragraph's receipt says its numbering is a singleLevel one. */
function carriesSingleLevelReceipt(paragraph: PmNode): boolean {
  const source = paragraph.attrs?.source as Record<string, unknown> | null | undefined;
  return !!source && typeof source === "object" && source.numberingSingleLevel === 1;
}

/** Whether `list` roots a singleLevel numbering: a paragraph of its own items carries the receipt. */
export function rootsSingleLevelNumbering(list: PmNode): boolean {
  let found = false;
  list.forEach((item) => {
    if (found || item.type.name !== "listItem") return;
    item.forEach((child) => {
      if (!found && child.type.name === "paragraph" && carriesSingleLevelReceipt(child)) found = true;
    });
  });
  return found;
}

/** Word's default tab interval for this document, in points. */
function defaultTabStopPt(doc: PmNode): number {
  const twips = normalizeWordDocumentSettings(doc.attrs.wordSettings)?.defaultTabStopTwips;
  return typeof twips === "number" && twips > 0 ? twips / 20 : 36;
}

interface SingleLevelItem {
  /** Position of the item's first paragraph. */
  pos: number;
  paragraph: PmNode;
}

/**
 * Where a numbered singleLevel list's level draws its number and its text, in
 * points: the definition the list states, else the numbering layout one of
 * its items' paragraphs carries (Word's level ind left / hanging). Null when
 * neither says.
 */
function orderedLevelPositions(list: PmNode): { indentPt: number; alignAtPt: number } | null {
  const level = normalizeListDefinition(list.attrs.listDefinition)?.levels[0];
  if (level) return { indentPt: level.indentPt, alignAtPt: level.alignAtPt };
  let found: { indentPt: number; alignAtPt: number } | null = null;
  list.forEach((item) => {
    const paragraph = item.firstChild;
    if (found || item.type.name !== "listItem" || paragraph?.type.name !== "paragraph") return;
    const layout = readDocumentNumberingLayout(paragraph.attrs as Record<string, unknown>);
    if (layout)
      found = {
        indentPt: layout.levelLeftTwips / 20,
        alignAtPt: (layout.levelLeftTwips - layout.levelHangingTwips) / 20,
      };
  });
  return found;
}

/**
 * The singleLevel list the selection is in and the items it covers (their
 * first paragraphs), or null: the list must be a bullet list stating its
 * numbering or a numbered list (reading 589), not nested in another item,
 * rooting a singleLevel numbering.
 */
function singleLevelItemsAt(
  state: EditorState,
): { items: SingleLevelItem[]; levelIndentPt: number; levelMarkerPt: number } | null {
  if (singleLevelIndentOff()) return null;
  const { $from, $to } = state.selection;
  let listDepth = -1;
  for (let depth = $from.depth; depth > 0; depth -= 1) {
    const name = $from.node(depth).type.name;
    if (name === "bulletList" || name === "orderedList" || name === "taskList") {
      listDepth = depth;
      break;
    }
  }
  if (listDepth < 1) return null;
  const list = $from.node(listDepth);
  const ordered = list.type.name === "orderedList";
  if (list.type.name !== "bulletList" && !ordered) return null;
  // The list's root: itself, or the bullet list it is nested in item by item
  // (reading 588 reads a singleLevel numbering's deeper levels as such lists,
  // drawn with its first level; truth rr95-single-indent2 s1-out: Decrease
  // Indent on an ilvl-1 item indents it too, its w:ilvl kept).
  let rootDepth = listDepth;
  while (
    !ordered &&
    rootDepth > 2 &&
    !ownBulletListDefinition($from.node(rootDepth)) &&
    $from.node(rootDepth - 1).type.name === "listItem" &&
    $from.node(rootDepth - 2).type.name === "bulletList"
  )
    rootDepth -= 2;
  const root = $from.node(rootDepth);
  if (rootDepth > 1 && $from.node(rootDepth - 1).type.name === "listItem") return null;
  const level = ordered ? orderedLevelPositions(root) : ownBulletListDefinition(root)?.levels[0];
  if (!level || !rootsSingleLevelNumbering(root)) return null;
  const listStart = $from.before(listDepth);
  const first = $from.index(listDepth);
  // A selection running out of the list covers its items to the end.
  const last =
    $to.depth >= listDepth && $to.before(listDepth) === listStart ? $to.index(listDepth) : list.childCount - 1;
  const items: SingleLevelItem[] = [];
  list.forEach((item, offset, index) => {
    if (index < first || index > last || item.type.name !== "listItem") return;
    const paragraph = item.firstChild;
    if (paragraph?.type.name === "paragraph") items.push({ pos: listStart + 1 + offset + 1, paragraph });
  });
  return items.length ? { items, levelIndentPt: level.indentPt, levelMarkerPt: level.alignAtPt } : null;
}

/**
 * The left indent Increase (1) / Decrease (-1) Indent gives an item whose
 * paragraph states `leftPt` and `firstLinePt` (its hanging, negative), in a
 * singleLevel list whose level draws the marker at `levelMarkerPt` and the
 * text at `levelIndentPt`: the marker to the next / previous default tab
 * stop or the level's own position, whichever is nearer; null when it
 * cannot move (the marker at 0 going out, or past Word's 22-inch limit).
 * PURE.
 */
export function singleLevelItemLeftPt(
  leftPt: number,
  firstLinePt: number,
  levelMarkerPt: number,
  levelIndentPt: number,
  tabPt: number,
  direction: 1 | -1,
): number | null {
  const marker = leftPt + firstLinePt;
  let next: number | null = null;
  if (direction > 0) {
    next = (Math.floor(marker / tabPt + EPSILON_PT / tabPt) + 1) * tabPt;
    if (levelMarkerPt > marker + EPSILON_PT && levelMarkerPt < next) next = levelMarkerPt;
  } else {
    const below = Math.ceil(marker / tabPt - EPSILON_PT / tabPt) - 1;
    next = below >= 0 ? below * tabPt : null;
    if (levelMarkerPt < marker - EPSILON_PT && (next === null || levelMarkerPt > next)) next = levelMarkerPt;
  }
  if (next === null || next < 0) return null;
  const left = Math.round((next - firstLinePt) * 100) / 100;
  if (left > MAX_LIST_POSITION_PT) return null;
  // At the level's own position the item states the level's indent again.
  return Math.abs(next - levelMarkerPt) < EPSILON_PT ? levelIndentPt : left;
}

/** Whether Increase (1) / Decrease (-1) Indent here is a singleLevel list's paragraph indent. */
export function isSingleLevelIndent(state: EditorState): boolean {
  return singleLevelItemsAt(state) !== null;
}

/** Whether it moves any of the items (the button is enabled). */
export function canIndentSingleLevel(state: EditorState, direction: 1 | -1): boolean {
  const found = singleLevelItemsAt(state);
  if (!found) return false;
  const tabPt = defaultTabStopPt(state.doc);
  return found.items.some(({ paragraph }) => nextLeft(paragraph, found, tabPt, direction) !== null);
}

function nextLeft(
  paragraph: PmNode,
  found: { levelIndentPt: number; levelMarkerPt: number },
  tabPt: number,
  direction: 1 | -1,
): number | null {
  const left = typeof paragraph.attrs.indentLeftPt === "number" ? paragraph.attrs.indentLeftPt : found.levelIndentPt;
  const firstLine =
    typeof paragraph.attrs.firstLineIndentPt === "number"
      ? paragraph.attrs.firstLineIndentPt
      : found.levelMarkerPt - found.levelIndentPt;
  const next = singleLevelItemLeftPt(left, firstLine, found.levelMarkerPt, found.levelIndentPt, tabPt, direction);
  return next === null || Math.abs(next - left) < EPSILON_PT ? null : next;
}

/**
 * Indent the selected items of a singleLevel list one stop in `direction`,
 * as Word does. True when the selection is in such a list (the command is
 * this one, even where no item can move further: Word then does nothing);
 * false, nothing changed, anywhere else.
 */
export function indentSingleLevelItems(state: EditorState, tr: Transaction, direction: 1 | -1): boolean {
  const found = singleLevelItemsAt(state);
  if (!found) return false;
  const tabPt = defaultTabStopPt(state.doc);
  for (const { pos, paragraph } of found.items) {
    const left = nextLeft(paragraph, found, tabPt, direction);
    if (left === null) continue;
    tr.setNodeMarkup(tr.mapping.map(pos), undefined, { ...paragraph.attrs, indentLeftPt: left });
  }
  return true;
}
