/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A mark on an inline atom that survives the collaboration room.
 *
 * The room's binding (y-tiptap) keeps an element's attributes, never the
 * marks on an inline atom (the server's document_page_causal_crdt._normalize
 * drops them the same way), so a mark on a note reference, a line break or a
 * field was gone once the page came back from the room. Such a mark is
 * carried as the atom's own attribute, as the break's run formatting already
 * is (documentHardBreakRunFormat `docxRunMarks`):
 *
 * - while the mark is on the atom, the attribute states it;
 * - an atom with the attribute and no such mark takes the mark back (the page
 *   read from the room), unless this very change took the mark off (an
 *   accepted insertion, a deleted comment), in which case the attribute goes
 *   too.
 *
 * Each carried mark is one extension made here: the tracked insertion
 * (atomTrackedInsertionCarrier) and the comment ranges a field or a
 * cross-reference stands in (atomCommentCarrier). The API reads the same
 * attributes (document_export_revision_policy, document_docx_comments).
 */
import { Extension } from "@tiptap/core";
import type { Mark, MarkType, Node as ProseMirrorNode } from "@tiptap/pm/model";
import { Plugin, type Transaction } from "@tiptap/pm/state";
import {
  AddMarkStep,
  AddNodeMarkStep,
  AttrStep,
  Mapping,
  RemoveMarkStep,
  RemoveNodeMarkStep,
} from "@tiptap/pm/transform";

import { imeSafeAppendTransaction } from "@mrnote/core/web/components/console/editor/native-document/imeCompositionGuard.ts";

export interface AtomMarkCarrierSpec<Carrier> {
  /** The extension's name. */
  name: string;
  /** The mark carried. */
  markName: string;
  /** The atom attribute carrying it. */
  attr: string;
  /** Its HTML attribute (rich copy and paste); `null`: never read from or
   * written to HTML, the mark's own markup deciding what a paste keeps. */
  htmlAttr: string | null;
  /** The atoms that carry it. */
  types: ReadonlySet<string>;
  /** The carrier in canonical form, `null` for none. */
  normalize: (value: unknown) => Carrier | null;
  /** What the atom's marks of this type state, `null` for nothing. */
  fromMarks: (marks: readonly Mark[]) => Carrier | null;
  /** The marks the carrier states. */
  toMarks: (markType: MarkType, carrier: Carrier) => Mark[];
}

interface Touched {
  ranges: [number, number][];
  /** Ranges (final positions) a removed mark of the carried type covered. */
  cleared: [number, number][];
}

function touchedRanges(transactions: readonly Transaction[], size: number, markName: string): Touched {
  const touched: Touched = { ranges: [], cleared: [] };
  const allMaps = transactions.flatMap((tr) => tr.mapping.maps);
  let offset = 0;
  for (const tr of transactions) {
    tr.steps.forEach((step, index) => {
      const later = new Mapping(allMaps.slice(offset + index + 1));
      const clamp = (pos: number) => Math.max(0, Math.min(size, pos));
      step.getMap().forEach((_oldStart, _oldEnd, newStart, newEnd) => {
        touched.ranges.push([clamp(later.map(newStart, -1)), clamp(later.map(newEnd, 1))]);
      });
      if (step instanceof AddMarkStep || step instanceof RemoveMarkStep) {
        const range: [number, number] = [clamp(later.map(step.from, 1)), clamp(later.map(step.to, -1))];
        touched.ranges.push(range);
        if (step instanceof RemoveMarkStep && step.mark.type.name === markName) touched.cleared.push(range);
      } else if (step instanceof AddNodeMarkStep || step instanceof RemoveNodeMarkStep || step instanceof AttrStep) {
        const pos = clamp(later.map(step.pos, 1));
        touched.ranges.push([pos, Math.min(size, pos + 1)]);
        if (step instanceof RemoveNodeMarkStep && step.mark.type.name === markName) {
          touched.cleared.push([pos, Math.min(size, pos + 1)]);
        }
      }
    });
    offset += tr.steps.length;
  }
  return touched;
}

export function createAtomMarkCarrier<Carrier>(spec: AtomMarkCarrierSpec<Carrier>) {
  const same = (a: unknown, b: unknown) => JSON.stringify(spec.normalize(a)) === JSON.stringify(spec.normalize(b));
  const carriedMarks = (node: ProseMirrorNode, markType: MarkType) => node.marks.filter((mark) => mark.type === markType);
  const restore = (tr: Transaction, pos: number, node: ProseMirrorNode, markType: MarkType, carrier: Carrier) => {
    for (const mark of spec.toMarks(markType, carrier)) {
      if (!mark.isInSet(node.marks)) tr.addNodeMark(pos, mark);
    }
  };

  return Extension.create({
    name: spec.name,

    addGlobalAttributes() {
      return [
        {
          types: [...spec.types],
          attributes: {
            [spec.attr]: {
              default: null,
              parseHTML: (element: HTMLElement) => {
                if (spec.htmlAttr === null) return null;
                const raw = element.getAttribute(spec.htmlAttr);
                if (!raw || raw.length > 32_768) return null;
                try {
                  return spec.normalize(JSON.parse(raw));
                } catch {
                  return null;
                }
              },
              renderHTML: (attrs: Record<string, unknown>) => {
                const carrier = spec.htmlAttr === null ? null : spec.normalize(attrs[spec.attr]);
                return carrier && spec.htmlAttr !== null ? { [spec.htmlAttr]: JSON.stringify(carrier) } : {};
              },
            },
          },
        },
      ];
    },

    // A page opened with the attribute only (stored from the room) shows its
    // marks at once; later loads replace the whole document and pass through
    // the plugin below.
    onCreate() {
      const { state, view } = this.editor;
      const markType = state.schema.marks[spec.markName];
      if (!markType) return;
      const tr = state.tr;
      state.doc.descendants((node, pos) => {
        if (!spec.types.has(node.type.name)) return true;
        const carrier = spec.normalize(node.attrs[spec.attr]);
        if (carrier && carriedMarks(node, markType).length === 0) restore(tr, pos, node, markType, carrier);
        return false;
      });
      if (tr.docChanged) view.dispatch(tr.setMeta("addToHistory", false));
    },

    addProseMirrorPlugins() {
      return [
        new Plugin({
          appendTransaction: imeSafeAppendTransaction((transactions, _old, state) => {
            if (!transactions.some((tr) => tr.docChanged)) return null;
            const markType = state.schema.marks[spec.markName];
            if (!markType) return null;
            const size = state.doc.content.size;
            const { ranges, cleared } = touchedRanges(transactions, size, spec.markName);
            if (ranges.length === 0) return null;
            const tr = state.tr;
            const seen = new Set<number>();
            const visit = (node: ProseMirrorNode, pos: number) => {
              if (!spec.types.has(node.type.name) || seen.has(pos)) return;
              seen.add(pos);
              const marks = carriedMarks(node, markType);
              const carried = node.attrs[spec.attr];
              if (marks.length > 0) {
                const wanted = spec.fromMarks(marks);
                if (!same(wanted, carried)) tr.setNodeAttribute(pos, spec.attr, wanted);
                return;
              }
              const carrier = spec.normalize(carried);
              if (!carrier) {
                if (carried != null) tr.setNodeAttribute(pos, spec.attr, null);
                return;
              }
              if (cleared.some(([from, to]) => pos >= from && pos < to)) {
                tr.setNodeAttribute(pos, spec.attr, null);
              } else {
                restore(tr, pos, node, markType, carrier);
              }
            };
            for (const [from, to] of ranges) {
              const start = Math.max(0, Math.min(from, to));
              const end = Math.min(size, Math.max(from, to));
              if (end > start) state.doc.nodesBetween(start, end, (node, pos) => (visit(node, pos), true));
              else {
                const node = state.doc.nodeAt(start);
                if (node) visit(node, start);
              }
            }
            return tr.docChanged ? tr.setMeta("addToHistory", false) : null;
          }),
        }),
      ];
    },
  });
}
