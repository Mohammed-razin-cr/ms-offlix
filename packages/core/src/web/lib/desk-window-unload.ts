"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useRef } from "react";
import { getPageYjsTransportSnapshot } from "./collab/ws-provider";


















const probes = new Map<string, () => boolean>();

/** Whether desk window `windowId` has an editor mounted that answers for it (none: nothing of it is unsaved here). */
export function deskWindowEditorRegistered(windowId: string): boolean {
  return probes.has(windowId);
}

export function deskWindowCanUnload(windowId: string): boolean {
  const probe = probes.get(windowId);
  if (!probe) return false;
  let answer = false;
  try {
    answer = probe();
  } catch {
    answer = false;
  }
  answers.set(windowId, answer);
  return answer;
}

// What the desk was last told, for a probe (window.__deskUnloadWhy, beside __deskWake): each window's last answer,
// and for each page the first thing that kept its editor (or "ok"). A window that said no while its page says "ok"
// was kept by its editor's own condition. Strings and booleans only -- it holds no editor.
const answers = new Map<string, boolean>();
const pageReasons = new Map<string, string>();

export function deskUnloadWhy(): { windows: Record<string, boolean>; pages: Record<string, string> } {
  return { windows: Object.fromEntries(answers), pages: Object.fromEntries(pageReasons) };
}
if (typeof window !== "undefined" &&
    (process.env.NODE_ENV !== "production" || (window as unknown as { __deskWakeOn?: boolean }).__deskWakeOn === true)) {
  (window as unknown as { __deskUnloadWhy?: typeof deskUnloadWhy }).__deskUnloadWhy = deskUnloadWhy;
}

/** Register the editor of desk window `windowId` (none for an editor that is
 * not a desk window's: embedded, a guest page). `canUnload` is read when the
 * desk asks, always the latest one. */
export function useDeskWindowUnloadable(
  windowId: string | undefined,
  canUnload: () => boolean,
): void {
  const latest = useRef(canUnload);
  useEffect(() => {
    latest.current = canUnload;
  });
  useEffect(() => {
    if (!windowId) return;
    const probe = () => latest.current();
    probes.set(windowId, probe);
    return () => {
      if (probes.get(windowId) === probe) {
        probes.delete(windowId);
        answers.delete(windowId);
      }
    };
  }, [windowId]);
}

// ---------------------------------------------------------------------------

// is saved and quiet, nothing waits to reach its room, and it was last edited
// here at least DESK_UNLOAD_AFTER_LAST_EDIT_MS ago. An editor unloaded loses
// its undo history (it opens again from the saved copy), so a window edited
// in the last ten minutes keeps its editor and with it the recent undos.
// (A window with someone else in its room is never let go: the desk asks
// that itself, WindowCanvas.)

/** How long after this tab's last edit of a page its editor may be let go. */
export const DESK_UNLOAD_AFTER_LAST_EDIT_MS = 10 * 60_000;

const lastLocalEdit = new Map<string, number>();

/** A local edit of `pageId` was queued for saving (useAutosavedPageDocument). */
export function noteLocalPageEdit(pageId: string, now = Date.now()): void {
  lastLocalEdit.set(pageId, now);
}

/** When this tab last edited `pageId`, or null. */
export function lastLocalPageEdit(pageId: string): number | null {
  return lastLocalEdit.get(pageId) ?? null;
}

/** What of an editor's autosave the judgment reads (useAutosavedPageDocument). */
export interface DeskUnloadSaveState {
  readonly saveStatus: string;
  readonly isDirty: boolean;
  readonly isSaving: boolean;
  readonly hasConflict: boolean;
  readonly isLocalAuthorityPending: boolean;
  readonly loading: boolean;
}

/** Whether a page editor may be let go now as far as its page goes; each editor
 * adds what is its own alone (a dialog, a show, an insertion still working). */
export function pageEditorMayUnload(pageId: string, saved: DeskUnloadSaveState, now = Date.now()): boolean {
  const reason = pageKeeps(pageId, saved, now);
  pageReasons.set(pageId, reason ?? "ok");
  return reason === null;
}

/** The first thing that keeps the page's editor, or null. */
function pageKeeps(pageId: string, saved: DeskUnloadSaveState, now: number): string | null {
  if (saved.saveStatus !== "saved") return `saveStatus:${saved.saveStatus}`;
  if (saved.isDirty) return "dirty";
  if (saved.isSaving) return "saving";
  if (saved.hasConflict) return "conflict";
  if (saved.isLocalAuthorityPending) return "localAuthorityPending";
  if (saved.loading) return "loading";
  const transport = getPageYjsTransportSnapshot(pageId);
  if (transport.state === "live" && transport.pendingUpdates === true) return "roomPending";
  const edited = lastLocalEdit.get(pageId);
  if (edited !== undefined && now - edited < DESK_UNLOAD_AFTER_LAST_EDIT_MS) return `editedAgo:${Math.round((now - edited) / 1000)}s`;
  return null;
}



export function othersInRoom(peers: ReadonlyArray<{ readonly userId: string }> | null | undefined, selfId: string | null | undefined): boolean {
  return (peers ?? []).some((peer) => peer.userId !== selfId);
}


// ---------------------------------------------------------------------------

// hidden document editor goes on changing its own DOM -- the pagination background flag about every 1.9 s, and in a
// large document line boxes, floats and their styles by the hundred thousand -- none of which the person did. A page
// editor announces its real edits (its own and a collaborator's) with DESK_CONTENT_EDITED_EVENT on its root, marked
// DESK_EDITS_ANNOUNCED_ATTR; a window without such an editor is watched for DOM changes, the editors' own layout and
// pagination attributes below excepted (not `style` as a whole).

/** A page editor's document changed for real (local or remote), dispatched on its root; it bubbles. */
export const DESK_CONTENT_EDITED_EVENT = "mrai:desk-content-edited";
/** On an editor root that announces its edits (DESK_CONTENT_EDITED_EVENT): its DOM changes are not watched. */
export const DESK_EDITS_ANNOUNCED_ATTR = "data-desk-edits-announced";

export function announceDeskContentEdited(root: Element | null | undefined): void {
  root?.dispatchEvent(new Event(DESK_CONTENT_EDITED_EVENT, { bubbles: true }));
}

/** The editors' own layout and pagination attributes: changing them is not the window changing. */
export const DESK_LAYOUT_ATTRIBUTES: ReadonlySet<string> = new Set([
  "data-pagination-background",
  "data-pagination-ledger-deferred",
  "data-docs-engine-line",
  "data-docs-engine-base-spacing",
  "data-docs-engine-base-word-spacing",
  "data-tab-measure-unjustified",
  "data-docs-justified-shrink",
  "data-docs-justified-shrink-pending",
  "data-docs-auto-line-spacing-pending",
  "data-document-auto-intermediates",
  "data-float-mode",
  "data-picture-float-css",
  "data-band-float",
  "data-float-page-room",
  "data-band-empty-line",
  "data-document-live-target",
  "data-page-physical-parity",
]);
