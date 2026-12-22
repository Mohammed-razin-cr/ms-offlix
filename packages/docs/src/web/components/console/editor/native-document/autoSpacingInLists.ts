"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Word's automatic paragraph gaps ("Auto" spacing, `w:beforeAutospacing` /
 * `w:afterAutospacing`, ECMA-376 17.3.1.33) as a paragraph joins or leaves a
 * list. Word sets the items of one list one under the other -- no automatic
 * gap between two items of the same list -- and keeps its 14 pt where the
 * list meets other text (the import reads it so, `_autospacing_joins_list_items`).
 * The page states the resolved gap and, since reading generation 576, where
 * an automatic one comes from (`source.autoSpacing`); a command that numbers
 * such a paragraph into a list, or takes it out, left the old gap drawn
 * (corpus R575-D05 WALK1: an auto-spaced paragraph numbered into a list stood
 * 14 pt from the next item where Word draws none).
 *
 * Only a structural change runs the pass, and only paragraphs with a receipt
 * change; a table cell's paragraphs keep the gaps the import read (Word draws
 * none at a cell's edge). A gap the author sets (Paragraph, Line and
 * Paragraph Spacing) takes that side's receipt away at once, as Word's
 * w:beforeAutospacing="0" does (the save writes it): the pass judges by the
 * receipt, the value only as a fallback, so a gap set to exactly 14 pt or 0
 * stays. `window.__docsAutoSpacingListsOff = true`: off.
 */

const RECOMPUTE_META = "autoSpacingInListsRecompute";

import { Extension } from "@tiptap/core";
import type { Node as PmNode } from "@tiptap/pm/model";
import { Plugin, type Transaction } from "@tiptap/pm/state";
import { AttrStep, ReplaceAroundStep, ReplaceStep } from "@tiptap/pm/transform";
import { imeSafeAppendTransaction } from "@mrnote/core/web/components/console/editor/native-document/imeCompositionGuard.ts";

const AUTOMATIC_GAP_PT = 14;
const LIST_TYPES = new Set(["bulletList", "orderedList", "taskList"]);
const ITEM_TYPES = new Set(["listItem", "taskItem"]);
const CELL_TYPES = new Set(["tableCell", "tableHeader"]);

type Side = "before" | "after";

function receipt(node: PmNode): Partial<Record<Side, string>> | null {
  const source = (node.attrs as Record<string, unknown>).source;
  if (!source || typeof source !== "object") return null;
  const auto = (source as Record<string, unknown>).autoSpacing;
  return auto && typeof auto === "object" ? (auto as Partial<Record<Side, string>>) : null;
}

function structural(transactions: readonly Transaction[]): boolean {
  return transactions.some((tr) =>
    tr.steps.some(
      (step) =>
        step instanceof ReplaceAroundStep ||
        (step instanceof ReplaceStep && (step as unknown as { slice: { content: { firstChild: PmNode | null } } }).slice.content.firstChild?.isBlock === true),
    ),
  );
}

/** Each paragraph of the document in order, with the list it is an item of
 *  (null outside a list) and whether it stands in a table cell. */
function paragraphsInOrder(doc: PmNode): Array<{ node: PmNode; pos: number; list: PmNode | null; inCell: boolean }> {
  const found: Array<{ node: PmNode; pos: number; list: PmNode | null; inCell: boolean }> = [];
  const walk = (parent: PmNode, offset: number, list: PmNode | null, inCell: boolean) => {
    parent.forEach((child, childOffset) => {
      const pos = offset + childOffset;
      if (child.type.name === "paragraph") {
        found.push({ node: child, pos, list, inCell });
        return;
      }
      if (child.isTextblock || child.isLeaf) return;
      const inList = LIST_TYPES.has(child.type.name) ? child : ITEM_TYPES.has(child.type.name) ? list : null;
      walk(child, pos + 1, inList, inCell || CELL_TYPES.has(child.type.name));
    });
  };
  walk(doc, 0, null, false);
  return found;
}

/** The automatic gaps Word draws for each paragraph that has a receipt. */
export function automaticGapUpdates(doc: PmNode): Array<{ pos: number; attrs: Record<string, unknown> }> {
  const paragraphs = paragraphsInOrder(doc);
  const updates: Array<{ pos: number; attrs: Record<string, unknown> }> = [];
  paragraphs.forEach((entry, index) => {
    const auto = receipt(entry.node);
    if (!auto || entry.inCell) return;
    const attrs = entry.node.attrs as Record<string, unknown>;
    const next: Record<string, unknown> = {};
    const want = (side: Side): number | null => {
      if (!auto[side]) return null;
      const neighbour = paragraphs[side === "before" ? index - 1 : index + 1];
      if (side === "before" && !neighbour) return null; // the document's top: as read
      if (entry.list && neighbour && neighbour.list === entry.list) return 0;
      return AUTOMATIC_GAP_PT;
    };
    for (const [side, key] of [["before", "spaceBefore"], ["after", "spaceAfter"]] as const) {
      const value = want(side);
      const current = attrs[key];
      // Only a gap Word resolves automatically moves: 14 or none.
      if (value === null || (current !== 0 && current !== AUTOMATIC_GAP_PT && current != null)) continue;
      if (current !== value) next[key] = value;
    }
    if (Object.keys(next).length) updates.push({ pos: entry.pos, attrs: { ...attrs, ...next } });
  });
  return updates;
}

/** The sides whose gap a transaction set by hand on a paragraph with a
 *  receipt, by the paragraph's position in the transaction's result. */
function authorSetSides(tr: Transaction): Map<number, Set<Side>> {
  const found = new Map<number, Set<Side>>();
  tr.steps.forEach((step, index) => {
    const before = tr.docs[index];
    let pos: number | null = null;
    if (step instanceof AttrStep) pos = (step as unknown as { pos: number }).pos;
    else if (step instanceof ReplaceAroundStep) pos = (step as unknown as { from: number }).from;
    if (pos === null) return;
    const old = before.nodeAt(pos);
    const after = (index + 1 < tr.docs.length ? tr.docs[index + 1] : tr.doc).nodeAt(pos);
    if (!old || !after || old.type.name !== "paragraph" || after.type.name !== "paragraph") return;
    const auto = receipt(after);
    if (!auto) return;
    const mapped = tr.mapping.slice(index + 1).map(pos);
    for (const [side, key] of [["before", "spaceBefore"], ["after", "spaceAfter"]] as const) {
      if (auto[side] && old.attrs[key] !== after.attrs[key]) {
        const sides = found.get(mapped) ?? new Set<Side>();
        sides.add(side);
        found.set(mapped, sides);
      }
    }
  });
  return found;
}

export const AutoSpacingInLists = Extension.create({
  name: "autoSpacingInLists",
  addProseMirrorPlugins() {
    return [
      new Plugin({
        appendTransaction: imeSafeAppendTransaction((transactions, _old, state) => {
          if (typeof window !== "undefined" && (window as Window & { __docsAutoSpacingListsOff?: boolean }).__docsAutoSpacingListsOff === true) return null;
          const authored = transactions.filter((tr) => tr.docChanged && !tr.getMeta(RECOMPUTE_META));
          if (!authored.length) return null;
          const tr = state.tr.setMeta(RECOMPUTE_META, true);
          // A gap set by hand: its side is no longer automatic.
          authored.forEach((transaction, index) => {
            for (const [at, sides] of authorSetSides(transaction)) {
              const pos = authored.slice(index + 1).reduce((p, next) => next.mapping.map(p), at);
              const node = tr.doc.nodeAt(pos);
              const auto = node && node.type.name === "paragraph" ? receipt(node) : null;
              if (!node || !auto) continue;
              const kept = Object.fromEntries(Object.entries(auto).filter(([side]) => !sides.has(side as Side)));
              const source = { ...(node.attrs.source as Record<string, unknown>) };
              if (Object.keys(kept).length) source.autoSpacing = kept;
              else delete source.autoSpacing;
              tr.setNodeMarkup(pos, undefined, { ...node.attrs, source });
            }
          });
          if (structural(authored)) {
            for (const { pos, attrs } of automaticGapUpdates(tr.doc)) tr.setNodeMarkup(pos, undefined, attrs);
          }
          return tr.docChanged ? tr : null;
        }),
      }),
    ];
  },
});
