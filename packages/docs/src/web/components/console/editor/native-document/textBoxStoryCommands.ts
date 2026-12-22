/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Extension } from "@tiptap/core";
import { liftEmptyBlock } from "@tiptap/pm/commands";
import type { NodeRange } from "@tiptap/pm/model";
import { TextSelection } from "@tiptap/pm/state";
import { liftTarget } from "@tiptap/pm/transform";

import { TEXT_BOX_NODE_NAME } from "@mrnote/core/web/components/console/editor/native-document/contentControls.ts";

/**
 * A text box's paragraphs are the box's own story (Word's `w:txbxContent`): no block-type command takes one out of
 * its box. Word keeps a text box's paragraph in the box whatever style it is given, and Normal (Ctrl+Shift+N) or a
 * heading set twice change nothing about where it is.
 *
 * Tiptap's `setNode` (setParagraph, setHeading, toggleHeading, …) falls back to `clearNodes` when the block cannot
 * take the type in place -- and also when it already has exactly that type and those attributes, so there is nothing
 * to set -- and `clearNodes` lifts the block out of every wrapper it can, the text box included: the paragraph left
 * its box for the body, before the box (corpus R524-D04 LIVE L4: Heading 2 given twice to a box's first paragraph;
 * Ctrl+Alt+0 on any box paragraph). This is Tiptap's `clearNodes` with the lift held inside the nearest text box: a
 * paragraph in a list in a box still leaves the list, never the box. Everywhere else it is Tiptap's own.
 *
 * Enter on an empty paragraph is the same lift (`liftEmptyBlock`, before `splitBlock` in Enter's chain): the box's
 * last empty paragraph went out under the box, and one between two others split the box in two. In Word, Enter in
 * a text box always starts a new paragraph in it, so on a box's own empty paragraph the lift declines and Enter
 * splits the paragraph.
 */
export function liftDepthInsideTextBox(range: NodeRange, target: number | null | undefined): number | null {
  if (target == null) return null;
  for (let depth = range.depth; depth > target; depth -= 1) {
    if (range.$from.node(depth).type.name !== TEXT_BOX_NODE_NAME) continue;
    // The lift would carry the range out of this box: as far as the box's own content and no further.
    return depth >= range.depth ? null : depth;
  }
  return target;
}

export const TextBoxStoryCommands = Extension.create({
  name: "textBoxStoryCommands",

  addCommands() {
    return {
      liftEmptyBlock:
        () =>
        ({ state, dispatch }) => {
          const { selection } = state;
          if (
            selection instanceof TextSelection &&
            selection.$cursor &&
            selection.$cursor.depth > 0 &&
            selection.$cursor.parent.content.size === 0 &&
            selection.$cursor.node(selection.$cursor.depth - 1).type.name === TEXT_BOX_NODE_NAME
          ) {
            return false;
          }
          return liftEmptyBlock(state, dispatch);
        },
      clearNodes:
        () =>
        ({ state, tr, dispatch }) => {
          const { ranges } = tr.selection;
          if (!dispatch) return true;
          ranges.forEach(({ $from, $to }) => {
            state.doc.nodesBetween($from.pos, $to.pos, (node, pos) => {
              if (node.type.isText) return;
              const { doc, mapping } = tr;
              const $mappedFrom = doc.resolve(mapping.map(pos));
              const $mappedTo = doc.resolve(mapping.map(pos + node.nodeSize));
              const nodeRange = $mappedFrom.blockRange($mappedTo);
              if (!nodeRange) return;
              const target = liftDepthInsideTextBox(nodeRange, liftTarget(nodeRange));
              if (node.type.isTextblock) {
                const { defaultType } = $mappedFrom.parent.contentMatchAt($mappedFrom.index());
                tr.setNodeMarkup(nodeRange.start, defaultType);
              }
              if (target !== null) tr.lift(nodeRange, target);
            });
          });
          return true;
        },
    };
  },
});
