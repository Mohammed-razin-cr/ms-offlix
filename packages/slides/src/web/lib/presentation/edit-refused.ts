"use client";





















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useLayoutEffect, useRef, useState } from "react";

import { presentationPreviewSelection, setPresentationPreviewSelection } from "@mrnote/core/web/lib/presentation/text-selection.ts";

export const PRESENTATION_EDIT_REFUSED_EVENT = "mrai-presentation-edit-refused";

/** Tell the typing layers under `root` (the window's root element) that their last edit was refused. */
export function announcePresentationEditRefused(root: Element | null | undefined): void {
  if (!root) return;
  root.dispatchEvent(new CustomEvent(PRESENTATION_EDIT_REFUSED_EVENT, { bubbles: true }));
}

/** Whether a refusal dispatched from `event.target` concerns `element` (it stands inside that window). */
export function refusalReaches(event: Event, element: Element | null | undefined): boolean {
  const root = event.target;
  return Boolean(element && root instanceof Node && root.contains(element));
}

/**
 * Run `redraw` for every refusal that reaches `element()`, but never in the
 * middle of a composition typed into it: then once that composition ends.
 * Returns the listeners' teardown.
 */
export function onEditRefused(element: () => Element | null | undefined, redraw: () => void): () => void {
  const doc = typeof document === "undefined" ? null : document;
  if (!doc) return () => undefined;
  let composing = false;
  let pending = false;
  const inside = (event: Event) => {
    const target = event.target;
    const host = element();
    return Boolean(host && target instanceof Node && host.contains(target));
  };
  const onStart = (event: Event) => {
    if (inside(event)) composing = true;
  };
  const onEnd = (event: Event) => {
    if (!inside(event)) return;
    composing = false;
    if (pending) {
      pending = false;
      redraw();
    }
  };
  const onRefused = (event: Event) => {
    if (!refusalReaches(event, element())) return;
    if (composing) pending = true;
    else redraw();
  };
  doc.addEventListener("compositionstart", onStart, true);
  doc.addEventListener("compositionend", onEnd, true);
  doc.addEventListener(PRESENTATION_EDIT_REFUSED_EVENT, onRefused, true);
  return () => {
    doc.removeEventListener("compositionstart", onStart, true);
    doc.removeEventListener("compositionend", onEnd, true);
    doc.removeEventListener(PRESENTATION_EDIT_REFUSED_EVENT, onRefused, true);
  };
}

/**
 * A count of the refusals that reached the editable host `element()` (read
 * once per render): a key part that rebuilds the host from the window's words.
 * A host that had the focus gets it back on the rebuilt one, its caret where it
 * was, at most at the end of `words`.
 */
export function usePresentationEditRefusals(element: () => HTMLElement | null | undefined, words: string): number {
  const [count, setCount] = useState(0);
  const caret = useRef<{ start: number; end: number } | null>(null);
  const wordsRef = useRef(words);
  wordsRef.current = words;
  useEffect(
    () =>
      onEditRefused(element, () => {
        const host = element();
        const focused = Boolean(host && host.ownerDocument.activeElement && host.contains(host.ownerDocument.activeElement));
        caret.current = focused && host ? presentationPreviewSelection(host, host.textContent?.length ?? 0) : null;
        setCount((value) => value + 1);
      }),
    [element],
  );
  useLayoutEffect(() => {
    const kept = caret.current;
    caret.current = null;
    if (!kept || count === 0) return;
    const host = element();
    if (!host) return;
    host.focus({ preventScroll: true });
    const length = wordsRef.current.length;
    setPresentationPreviewSelection(host, Math.min(kept.start, length), Math.min(kept.end, length));
  }, [count, element]);
  return count;
}
