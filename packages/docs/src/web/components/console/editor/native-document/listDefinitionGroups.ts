/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Define New Number Format on a level of a numbering a bullet list states
 * (reading 572), as Word changes it: the level of the numbering's definition
 * changes, for every list Word counts as that list.
 *
 * Word keeps the numbering instance and changes the level in its abstract
 * definition (truth rr94-define-level-format): the bullet items and the
 * numbered items stay one list, the level's items still restart after each
 * bullet, and every list numbered from the same `w:abstractNum` changes with
 * it (case shared-level). The page states that definition on the bullet list
 * rooting the numbering (`listDefinition`), and an imported paragraph's
 * receipt names its abstract definition (`source.numberingAbstractNumId`,
 * reading 586). A list is known by its root: any paragraph of it carrying
 * the receipt names the list's (a paragraph split off since carries no
 * source at all, blockIds.ts).
 *
 * `globalThis.__docsBulletListDefinitionOff = true` (no bullet list states a
 * definition) leaves every list to the older path: the definition written on
 * the outermost ordered list, a numbering of its own.
 */

import type { Node as PmNode, ResolvedPos } from "@tiptap/pm/model";
import type { EditorState, Transaction } from "@tiptap/pm/state";

import { explicitOrderedListLevel, ownBulletListDefinition } from "@mrnote/core/web/components/console/editor/native-document/listDefinitionMarkers.ts";
import { definedListLevelAt } from "./listLevelCommands";
import {
  listStyleTypeForDefinition,
  normalizeListDefinition,
  presetListDefinition,
  type ListDefinition,
} from "@mrnote/core/web/components/console/editor/native-document/listLevelDefinition.ts";
import { normalizeListStyleType } from "@mrnote/core/web/components/console/editor/native-document/listNumbering.ts";

/** The numbering a bullet list states, as the caret's list draws from it. */
export interface BulletRootNumbering {
  /** Position of the bullet list stating the definition. */
  rootPos: number;
  root: PmNode;
  definition: ListDefinition;
  /** The definition's level the caret's list draws at. */
  level: number;
}

function innermostListDepth($pos: ResolvedPos): number {
  for (let depth = $pos.depth; depth > 0; depth -= 1) {
    const name = $pos.node(depth).type.name;
    if (name === "tableCell" || name === "tableHeader") return -1;
    if (name === "orderedList" || name === "bulletList") return depth;
  }
  return -1;
}

/**
 * The numbering at the selection when a bullet list roots it and the ordered
 * list the caret is in states no definition of its own (so the dialogs open
 * on, and write to, the bullet list's definition); null otherwise, and when
 * bullet lists state no definition (`__docsBulletListDefinitionOff`).
 */
export function bulletRootNumberingAt(state: EditorState): BulletRootNumbering | null {
  const $from = state.selection.$from;
  const depth = innermostListDepth($from);
  if (depth < 0 || $from.node(depth).type.name !== "orderedList") return null;
  const defined = definedListLevelAt($from, depth);
  if (!defined || defined.rootDepth < 1) return null;
  const root = $from.node(defined.rootDepth);
  if (root.type.name !== "bulletList" || !ownBulletListDefinition(root)) return null;
  // Every ordered list between the root and the caret inherits (none states
  // a definition, or the walk would have rooted the numbering there).
  return { rootPos: $from.before(defined.rootDepth), root, definition: defined.definition, level: defined.level };
}

function ownDefinition(list: PmNode): ListDefinition | null {
  return list.type.name === "orderedList"
    ? normalizeListDefinition(list.attrs.listDefinition)
    : ownBulletListDefinition(list);
}

/**
 * The `w:abstractNum` a list root's paragraphs name (reading 586), read from
 * its own levels (a nested list stating a definition of its own is another
 * numbering); null when none of them carries the receipt (a page read before
 * 586, or a list typed on the page).
 */
export function rootAbstractNumId(root: PmNode): number | null {
  let found: number | null = null;
  const visit = (node: PmNode, isRoot: boolean): void => {
    if (found !== null) return;
    if (!isRoot && (node.type.name === "orderedList" || node.type.name === "bulletList") && ownDefinition(node)) return;
    if (node.type.name === "paragraph") {
      const source = node.attrs.source as Record<string, unknown> | null | undefined;
      const value = source && typeof source === "object" ? source.numberingAbstractNumId : undefined;
      if (typeof value === "number" && Number.isInteger(value) && value >= 0) found = value;
      return;
    }
    node.forEach((child) => visit(child, false));
  };
  visit(root, true);
  return found;
}

/** The list roots of the document: a list that states a definition, or a list that is not nested in an item. */
function listRoots(doc: PmNode): { pos: number; node: PmNode }[] {
  const roots: { pos: number; node: PmNode }[] = [];
  doc.descendants((node, pos, parent) => {
    const name = node.type.name;
    if (name !== "orderedList" && name !== "bulletList") return true;
    if (ownDefinition(node) || parent?.type.name !== "listItem") roots.push({ pos, node });
    return true;
  });
  return roots;
}

/** A level as one string: normalized as stored, its keys in one order (a gallery preset and a stored level differ in key order alone). */
function levelKey(level: unknown): string {
  const sorted = (value: unknown): unknown =>
    Array.isArray(value)
      ? value.map(sorted)
      : value !== null && typeof value === "object"
        ? Object.fromEntries(
            Object.keys(value as Record<string, unknown>)
              .filter((key) => (value as Record<string, unknown>)[key] !== undefined)
              .sort()
              .map((key) => [key, sorted((value as Record<string, unknown>)[key])]),
          )
        : value;
  return JSON.stringify(sorted(level));
}









function changedLevels(before: ListDefinition, after: ListDefinition): number[] {
  const from = normalizeListDefinition(before) ?? before;
  const to = normalizeListDefinition(after) ?? after;
  return to.levels
    .map((level, index) => (levelKey(level) === levelKey(from.levels[index]) ? -1 : index))
    .filter((index) => index >= 0);
}

/**
 * Write `definition` (the dialog's, made from the numbering's own) to the
 * bullet list rooting the numbering, and the levels it changes to every
 * other list root of the same abstract definition. False, nothing written,
 * when the change reaches the level the bullet list's own items are drawn
 * at (a Multilevel List turning the bullets into numbers is the ordered
 * list's, the older path) or changes nothing.
 */
export function applyBulletRootDefinition(
  tr: Transaction,
  numbering: BulletRootNumbering,
  definition: ListDefinition,
): boolean {
  const changed = changedLevels(numbering.definition, definition);
  const ownLevel = explicitOrderedListLevel(numbering.root) ?? 0;
  if (!changed.length || changed.includes(ownLevel)) return false;
  tr.setNodeMarkup(numbering.rootPos, undefined, { ...numbering.root.attrs, listDefinition: definition });
  const abstractNumId = rootAbstractNumId(numbering.root);
  if (abstractNumId === null) return true;
  for (const { pos, node } of listRoots(tr.doc)) {
    if (pos === numbering.rootPos || rootAbstractNumId(node) !== abstractNumId) continue;
    // A list of the same abstract definition: Word's one list. Its own
    // definition (an instance may override a level) takes the changed levels;
    // a list stating none draws the definition the numbering had.
    const base = ownDefinition(node) ?? numbering.definition;
    if (node.type.name === "bulletList" && changed.includes(explicitOrderedListLevel(node) ?? 0)) continue;
    const next = normalizeListDefinition({
      levels: base.levels.map((level, index) => (changed.includes(index) ? definition.levels[index] : level)),
    });
    if (!next) continue;
    tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      listDefinition: next,
      ...(node.type.name === "orderedList" ? { listStyleType: listStyleTypeForDefinition(next) } : {}),
    });
  }
  return true;
}

/** `globalThis.__docsOrderedRootDefinitionInPlaceOff = true`: a numbered list's new definition stays its own (A/B). */
function orderedRootDefinitionInPlaceOff(): boolean {
  return (globalThis as { __docsOrderedRootDefinitionInPlaceOff?: unknown }).__docsOrderedRootDefinitionInPlaceOff === true;
}

/**
 * `globalThis.__docsOrderedRootBulletSkipOff = true`: a bullet list of the
 * group that states no definition of its own takes one from the numbered
 * list's change, as 31e77856ecf did (A/B).
 */
function orderedRootBulletSkipOff(): boolean {
  return (globalThis as { __docsOrderedRootBulletSkipOff?: unknown }).__docsOrderedRootBulletSkipOff === true;
}

/**
 * Define New Number Format on a numbered list whose numbering the package
 * holds (its paragraphs name their `w:abstractNum`, reading 586), as Word
 * changes it (truth rr94-define-level-format, the same list-template level
 * change as for a bullet root): the levels `definition` changes from the
 * list's own (`previous`, the root's attrs before the dialog wrote it) change
 * for every other list root of the same abstract definition too, Word's one
 * list. The caller has written `definition` to the root at `rootPos`.
 * Nothing for a list without the receipt (a page read before 586, a list
 * typed on the page), or with the switch off.
 */
export function applyOrderedRootDefinitionToGroup(
  tr: Transaction,
  rootPos: number,
  previous: PmNode,
  definition: ListDefinition,
): void {
  if (orderedRootDefinitionInPlaceOff()) return;
  const abstractNumId = rootAbstractNumId(previous);
  if (abstractNumId === null) return;
  const before =
    normalizeListDefinition(previous.attrs.listDefinition) ??
    presetListDefinition(normalizeListStyleType(previous.attrs.listStyleType));
  const changed = changedLevels(before, definition);
  if (!changed.length) return;
  for (const { pos, node } of listRoots(tr.doc)) {
    if (pos === rootPos || rootAbstractNumId(node) !== abstractNumId) continue;
    if (node.type.name === "bulletList" && changed.includes(explicitOrderedListLevel(node) ?? 0)) continue;
    // A bullet list stating no definition of its own (every bullet list while
    // reading 572 is off, a gallery ladder with it on) is never given one here:
    // the reading would not state it, the page reopened from the file loses it
    // again, and an older page drops the attribute (web protocol 6). Its
    // paragraphs stay their numbering's; the save then writes the numbered
    
    
    // numbered list states that numbering (the gallery cannot draw its number
    // level), so it still changes with the group.
    if (node.type.name === "bulletList" && !ownDefinition(node) && !orderedRootBulletSkipOff()) continue;
    const base =
      ownDefinition(node) ??
      (node.type.name === "orderedList" ? presetListDefinition(normalizeListStyleType(node.attrs.listStyleType)) : before);
    const next = normalizeListDefinition({
      levels: base.levels.map((level, index) => (changed.includes(index) ? definition.levels[index] : level)),
    });
    if (!next) continue;
    tr.setNodeMarkup(pos, undefined, {
      ...node.attrs,
      listDefinition: next,
      ...(node.type.name === "orderedList" ? { listStyleType: listStyleTypeForDefinition(next) } : {}),
    });
  }
}
