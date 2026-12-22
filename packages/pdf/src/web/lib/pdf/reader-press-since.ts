/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whether the reader has pressed on a page since a moment.
 *
 * A line that could not open yet is asked for again later on the reader's
 * behalf (the window's own save being read in, a peer's version). Asked for
 * seconds after, it opened whatever the reader had done meanwhile: they had
 * pressed another line, the first one opened over that press and the words
 * typed for the second went into the first. What they pressed last is what
 * they want; the older ask is let go. Presses off the pages (the ribbon, a
 * pane) choose no other line and leave it standing.
 */
export function watchPdfReaderPress(root: HTMLElement, forMs: number): () => boolean {
  let pressed = false;
  const stop = () => {
    root.removeEventListener("pointerdown", onPress, true);
    clearTimeout(timer);
  };
  const onPress = (event: Event) => {
    if (!(event.target instanceof Element) || !event.target.closest(".pdf-viewer__page")) return;
    pressed = true;
    stop();
  };
  root.addEventListener("pointerdown", onPress, true);
  const timer = setTimeout(stop, forMs);
  return () => pressed;
}
