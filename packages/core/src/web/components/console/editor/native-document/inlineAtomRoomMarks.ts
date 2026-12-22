/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * An inline atom's own marks (a bookmark around a field or a footnote
 * reference, a link over a picture) kept through the shared document as its
 * `roomMarks` attribute (lib/collab/atom-room-marks.ts, R545-D02: 38
 * bookmarks of a Word file and its NOTEREF targets were gone after any save
 * through the room, which carries an element's attributes and never its
 * marks).
 *
 * The plugin keeps the marks and the attribute equal on every atom a
 * transaction touches, as the other atom carriers do (atomMarkCarrier.ts):
 * - while the atom has carried marks, the attribute states them (a bookmark
 *   added, a link removed: the user's change goes to the room as the
 *   attribute);
 * - an atom with the attribute and no carried mark takes the marks back (an
 *   atom read from the room without its marks), unless this very change took
 *   them off, in which case the attribute goes too.
 * Marks another carrier keeps (runStyle, commentRanges, trackedInsertion) are
 * not carried here. The attribute is never drawn and never written to HTML;
 * the API folds it into the marks of a stored body.
 */
import { Extension } from "@tiptap/core";
import type { Mark, Node as ProseMirrorNode, Schema } from "@tiptap/pm/model";
import { Plugin, PluginKey, type Transaction } from "@tiptap/pm/state";
import {
  AddMarkStep,
  AddNodeMarkStep,
  AttrStep,
  Mapping,
  RemoveMarkStep,
  RemoveNodeMarkStep,
} from "@tiptap/pm/transform";

import {
  ROOM_MARKS_ATTR,
  ROOM_MARKS_CARRIER_TYPES,
  atomRoomMarks,
  isRoomMarksCarrier,
  roomMarkCarried,
  type RoomMark,
} from "../../../../lib/collab/atom-room-marks";
import { jsonEquals, type JsonValue } from "../../../../lib/collab/json-crdt";

import { imeSafeAppendTransaction } from "./imeCompositionGuard";
import { trustReadOnlyDocumentMutation } from "./readOnlyTransactionAuthority";

/** Set on the plugin's own transactions. */
export const INLINE_ATOM_ROOM_MARKS_META = "inlineAtomRoomMarksMirror";

/** The carried marks `node` holds, in the attribute's canonical form. */
function marksOf(node: ProseMirrorNode): RoomMark[] | null {
  return atomRoomMarks(node.type.name, node.marks.map((mark) => mark.toJSON()));
}

/** The marks `carried` states, as `node` inside `parent` can hold them, added
 * to the marks it has (each mark once; one an exclusive mark replaces goes). */
export function roomMarksToMarks(
  schema: Schema,
  node: ProseMirrorNode,
  parent: ProseMirrorNode | null,
  carried: readonly RoomMark[],
): readonly Mark[] {
  let marks: readonly Mark[] = node.marks;
  for (const json of carried) {
    const type = schema.marks[json.type];
    if (!type || (parent && !parent.type.allowsMarkType(type))) continue;
    let mark: Mark;
    try {
      mark = schema.markFromJSON(json);
    } catch {
      continue;
    }
    marks = mark.addToSet(marks);
  }
  return marks;
}

interface Touched {
  ranges: [number, number][];
  /** Ranges (final positions) a removed mark covered, with its type. */
  cleared: [number, number, string][];
}

function touchedRanges(transactions: readonly Transaction[], size: number): Touched {
  const touched: Touched = { ranges: [], cleared: [] };
  const allMaps = transactions.flatMap((tr) => tr.mapping.maps);
  const clamp = (pos: number) => Math.max(0, Math.min(size, pos));
  let offset = 0;
  for (const tr of transactions) {
    tr.steps.forEach((step, index) => {
      const later = new Mapping(allMaps.slice(offset + index + 1));
      step.getMap().forEach((_oldStart, _oldEnd, newStart, newEnd) => {
        touched.ranges.push([clamp(later.map(newStart, -1)), clamp(later.map(newEnd, 1))]);
      });
      if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
        const range: [number, number] = [clamp(later.map(step.from, 1)), clamp(later.map(step.to, -1))];
        touched.ranges.push(range);
        if (step instanceof RemoveMarkStep) touched.cleared.push([...range, step.mark.type.name]);
      } else if (step instanceof AddNodeMarkStep || step instanceof RemoveNodeMarkStep || step instanceof AttrStep) {
        const pos = clamp(later.map(step.pos, 1));
        touched.ranges.push([pos, Math.min(size, pos + 1)]);
        if (step instanceof RemoveNodeMarkStep) touched.cleared.push([pos, Math.min(size, pos + 1), step.mark.type.name]);
      }
    });
    offset += tr.steps.length;
  }
  return touched;
}

/** Make the atom at `pos` say the same thing twice; `cleared`: this change
 * took a mark off it. */
function reconcileAtom(tr: Transaction, pos: number, node: ProseMirrorNode, cleared: boolean, restoreOnly = false): void {
  const stated = node.attrs[ROOM_MARKS_ATTR];
  const carried = atomRoomMarks(node.type.name, stated);
  const wanted = marksOf(node);
  if (restoreOnly && (wanted || !carried)) return;
  if (wanted) {
    if (!carried || !jsonEquals(wanted as unknown as JsonValue, carried as unknown as JsonValue)) {
      tr.setNodeAttribute(pos, ROOM_MARKS_ATTR, wanted);
    }
    return;
  }
  if (!carried) {
    if (stated != null) tr.setNodeAttribute(pos, ROOM_MARKS_ATTR, null);
    return;
  }
  // A carried mark the atom lost by this very change (an Undo, a removed
  // link that covered it, Remove Bookmark) is gone: the attribute follows.
  // Its marks lost on the way from the room are put back.
  if (cleared) {
    tr.setNodeAttribute(pos, ROOM_MARKS_ATTR, null);
    return;
  }
  const parent = tr.doc.resolve(pos).parent;
  const marks = roomMarksToMarks(tr.doc.type.schema, node, parent, carried);
  if (marks.length !== node.marks.length || marks.some((mark, index) => !mark.eq(node.marks[index]))) {
    tr.setNodeMarkup(pos, undefined, node.attrs, marks);
  }
}

/** The transaction reconciling every atom the transactions touched, or null. */
export function reconcileInlineAtomRoomMarks(transactions: readonly Transaction[], tr: Transaction): Transaction | null {
  const size = tr.doc.content.size;
  const { ranges, cleared } = touchedRanges(transactions, size);
  if (!ranges.length) return null;
  const seen = new Set<number>();
  const atoms: [number, boolean][] = [];
  const visit = (node: ProseMirrorNode, pos: number) => {
    if (!isRoomMarksCarrier(node.type.name) || seen.has(pos)) return;
    seen.add(pos);
    atoms.push([pos, cleared.some(([from, to, mark]) =>
      pos >= from && pos < to && roomMarkCarried(node.type.name, mark))]);
  };
  for (const [from, to] of ranges) {
    const start = Math.max(0, Math.min(from, to));
    const end = Math.min(size, Math.max(from, to));
    if (end > start) {
      tr.doc.nodesBetween(start, end, (node, pos) => {
        visit(node, pos);
        return !node.isInline;
      });
    } else {
      const node = tr.doc.nodeAt(start);
      if (node) visit(node, start);
    }
  }
  // Each atom is one position wide: a mark or attribute change keeps the
  // positions of every other.
  for (const [pos, wasCleared] of atoms.sort((a, b) => a[0] - b[0])) {
    const node = tr.doc.nodeAt(pos);
    if (node && isRoomMarksCarrier(node.type.name)) reconcileAtom(tr, pos, node, wasCleared);
  }
  return tr.docChanged ? tr.setMeta(INLINE_ATOM_ROOM_MARKS_META, true) : null;
}

/** Every atom of the document an editor is created with (it arrives in no
 * transaction) that holds the attribute and none of its marks takes them
 * back. Nothing is written the other way here: a page opened from its body
 * states the marks and no attribute, and writing it into every atom on open
 * would be an edit nobody made; the attribute follows the first change that
 * touches the atom, and a room is seeded with it by the API. */
export function reconcileDocumentInlineAtomRoomMarks(tr: Transaction): Transaction | null {
  const atoms: number[] = [];
  tr.doc.descendants((node, pos) => {
    if (isRoomMarksCarrier(node.type.name)) atoms.push(pos);
    return !node.isInline;
  });
  for (const pos of atoms) {
    const node = tr.doc.nodeAt(pos);
    if (node) reconcileAtom(tr, pos, node, false, true);
  }
  return tr.docChanged ? tr.setMeta(INLINE_ATOM_ROOM_MARKS_META, true) : null;
}

export const inlineAtomRoomMarksKey = new PluginKey("inlineAtomRoomMarks");

export const DocumentInlineAtomRoomMarks = Extension.create({
  name: "documentInlineAtomRoomMarks",
  onCreate({ editor }) {
    const tr = reconcileDocumentInlineAtomRoomMarks(editor.state.tr);
    if (!tr) return;
    // A representation sync, not an edit: no Undo step.
    trustReadOnlyDocumentMutation(tr, "layout-normalization");
    if (editor.state.storedMarks) tr.setStoredMarks(editor.state.storedMarks);
    editor.view.dispatch(tr);
  },
  addGlobalAttributes() {
    return [
      {
        types: [...ROOM_MARKS_CARRIER_TYPES],
        attributes: {
          [ROOM_MARKS_ATTR]: {
            default: null,
            // The room's carrier only: a copy keeps the marks' own markup.
            parseHTML: () => null,
            renderHTML: () => ({}),
          },
        },
      },
    ];
  },
  addProseMirrorPlugins() {
    const editor = this.editor;
    return [
      new Plugin({
        key: inlineAtomRoomMarksKey,
        // ProseMirror never hands a plugin its own appended transaction.
        appendTransaction: imeSafeAppendTransaction((transactions, _oldState, newState) => {
          if (!transactions.some((transaction) => transaction.docChanged)) return null;
          const tr = reconcileInlineAtomRoomMarks(transactions, newState.tr);
          if (tr && !editor.isEditable) trustReadOnlyDocumentMutation(tr, "layout-normalization");
          return tr;
        }),
      }),
    ];
  },
});
