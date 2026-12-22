/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Whether a keystroke whose focus is `target` is left on the notebook window
 * around `editor` rather than on anything of its own.
 *
 * A press on a window's chrome, or a button that does not take the focus
 * (WebKit and Safari never focus a button on click), leaves the focus on the
 * window's root (`.wm-window`, focusable with tabIndex -1) or, where nothing
 * takes it, on the body. In a desktop Office application Ctrl+Z there still
 * undoes the document; here it reached no editor at all. Such a keystroke is
 * the editor's when the focus is on something in its own window that holds
 * the editor (the window's root and the frames between them), or on the body
 * while that window is the one in front.
 *
 * Never a control of its own (a text field keeps its own undo; it does not
 * hold the editor), never another window, never an editor in no window.
 */
export function focusRestsOnWindowAround(
  editor: Element | null,
  target: EventTarget | null,
): boolean {
  if (!editor || !target || typeof (target as Node).nodeType !== "number") return false;
  const node = target as Node;
  const frame = editor.closest(".wm-window");
  if (!frame) return false;
  const doc = editor.ownerDocument;
  if (node === doc?.body || node === doc?.documentElement) {
    return frame.classList.contains("wm-window--focused");
  }
  return frame.contains(node) && node.contains(editor);
}

/** The pressable controls whose focus holds no text of their own. */
const PRESSED_CONTROL = 'button, [role="button"], [role="tab"], [role="radio"], [role="switch"], [role="checkbox"], [role="menuitemradio"]';

/**
 * Whether the focus is on a control of the editor's own that keeps no text
 * (a ribbon or status bar button Chromium focuses on click): Ctrl+Z there
 * undoes the document in Office, whichever control was pressed last. A text
 * field, a contenteditable surface and anything outside the editor are not.
 */
export function focusRestsOnEditorControl(
  editor: Element | null,
  target: EventTarget | null,
): boolean {
  if (!editor || !target || typeof (target as Node).nodeType !== "number") return false;
  const node = target as Node;
  if (node.nodeType !== 1 || !editor.contains(node)) return false;
  const element = node as HTMLElement;
  if (element.isContentEditable || element.closest("input, textarea, select, [contenteditable]")) return false;
  return element.matches(PRESSED_CONTROL);
}

/** Cmd/Ctrl+Z is undo, Cmd/Ctrl+Shift+Z and Ctrl+Y redo (Alt never). */
export function historyShortcutDirection(event: {
  key: string;
  metaKey: boolean;
  ctrlKey: boolean;
  shiftKey: boolean;
  altKey: boolean;
}): "undo" | "redo" | null {
  if (!(event.metaKey || event.ctrlKey) || event.altKey) return null;
  const key = event.key.toLowerCase();
  if (key === "z") return event.shiftKey ? "redo" : "undo";
  if (key === "y" && !event.shiftKey) return "redo";
  return null;
}

/**
 * The history shortcut (undo / redo) a keystroke asks of the editor in its
 * window when the focus is not in the editor itself: on the window around it
 * (`focusRestsOnWindowAround`; no focus at all counts as the page body), or on
 * a control of its own that keeps no text (`focusRestsOnEditorControl`) that
 * the editor also claims (`ownsControl`: e.g. a workbook keeps a dialog's
 * buttons to the dialog). `null` when the keystroke is no history shortcut or
 * the focus is anything else (a text field, another window, a surface of the
 * editor that undoes by itself). The one check an editor's window-level undo
 * forwarding needs; the dispatch, the `preventDefault` and the focus return
 * are the editor's own.
 */
export function windowHistoryShortcut(
  event: Parameters<typeof historyShortcutDirection>[0],
  editor: Element | null,
  active: Element | null,
  ownsControl: (editor: Element, active: Element) => boolean = () => true,
): "undo" | "redo" | null {
  const direction = historyShortcutDirection(event);
  if (!direction || !editor) return null;
  const target = active ?? editor.ownerDocument?.body ?? null;
  if (focusRestsOnWindowAround(editor, target)) return direction;
  if (active && focusRestsOnEditorControl(editor, active) && ownsControl(editor, active)) return direction;
  return null;
}
