"use client";
























/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { Extension } from "@tiptap/core";
import { Plugin, PluginKey, type EditorState } from "@tiptap/pm/state";
import { Decoration, DecorationSet, type EditorView } from "@tiptap/pm/view";

import { isWebKitEngine } from "@mrnote/core/web/lib/webkit-engine.ts";
import { paragraphMarksShown } from "./formattingMarksExtension";

export const PARAGRAPH_END_ANCHOR_CLASS = "mrnote-paragraph-end-anchor";

export const paragraphEndAnchorKey = new PluginKey("paragraphEndAnchor");

export function paragraphEndAnchorEngine(
  userAgent: string = typeof navigator === "undefined" ? "" : navigator.userAgent,
): boolean {
  if (typeof window !== "undefined" &&
    (window as Window & { __docsParagraphEndAnchorOff?: boolean }).__docsParagraphEndAnchorOff === true) {
    return false;
  }
  // Safari and every iOS browser; a WebKit web view (no "Safari/" token).
  return isWebKitEngine(userAgent) ||
    (/AppleWebKit\/\d/.test(userAgent) && !/\b(Chrome|Chromium|HeadlessChrome|Edg|OPR|jsdom)\//.test(userAgent));
}

/** Where the anchor stands: the end of the textblock a collapsed caret ends,
 * when that textblock holds something, with that textblock's position; else null. */
export function paragraphEndAnchorTarget(state: EditorState): { pos: number; blockPos: number } | null {
  const selection = state.selection;
  if (!selection.empty) return null;
  const $head = selection.$head;
  const block = $head.parent;
  if (!block.isTextblock || block.content.size === 0 || $head.parentOffset !== block.content.size) return null;
  return { pos: $head.pos, blockPos: $head.before() };
}

function anchorWidget(pos: number): Decoration {
  return Decoration.widget(
    pos,
    () => {
      const span = document.createElement("span");
      span.className = PARAGRAPH_END_ANCHOR_CLASS;
      span.setAttribute("contenteditable", "false");
      span.setAttribute("aria-hidden", "true");
      // In the line, taking no room: no width, no height, nothing to raise the
      // line's box (vertical-align: baseline, on the line's own baseline).
      span.style.cssText = "display:inline-block;width:0;height:0;overflow:hidden;vertical-align:baseline;";
      return span;
    },
    { side: 1, ignoreSelection: true, key: "paragraph-end-anchor", paragraphEndAnchor: true },
  );
}

export function paragraphEndAnchorPlugin(): Plugin {
  let anchorView: EditorView | null = null;
  // The paragraph the anchor stood in when a composition began: while one
  // runs the anchor stays at that paragraph's end and goes nowhere else.
  let atCompositionStart: number | null = null;
  let drawn: { doc: EditorState["doc"]; pos: number; set: DecorationSet } | null = null;
  return new Plugin({
    key: paragraphEndAnchorKey,
    props: {
      decorations: (state) => {
        if (!paragraphEndAnchorEngine() || paragraphMarksShown(state)) {
          drawn = null;
          atCompositionStart = null;
          return null;
        }
        const composing = anchorView?.composing === true;
        let target = paragraphEndAnchorTarget(state);
        if (!composing) atCompositionStart = target?.blockPos ?? null;
        else if (!target || target.blockPos !== atCompositionStart) target = null;
        if (!target) {
          drawn = null;
          return null;
        }
        if (drawn && drawn.doc === state.doc && drawn.pos === target.pos) return drawn.set;
        const set = DecorationSet.create(state.doc, [anchorWidget(target.pos)]);
        drawn = { doc: state.doc, pos: target.pos, set };
        return set;
      },
    },
    view: (view) => {
      anchorView = view;
      return { destroy: () => { if (anchorView === view) anchorView = null; } };
    },
  });
}

const ParagraphEndCaretAnchor = Extension.create({
  name: "paragraphEndCaretAnchor",
  addProseMirrorPlugins() {
    return [paragraphEndAnchorPlugin()];
  },
});

export default ParagraphEndCaretAnchor;
