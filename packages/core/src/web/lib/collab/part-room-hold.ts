/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Pages whose body a document part's live room holds in this tab
 * (lib/document-page-parts). A window remounts its content when someone else
 * saves its page, unless a live session delivers that content; a page room's
 * session says so through its transport (`getPageYjsTransportSnapshot`). A
 * part room is no page room, so it says so here. Without this every save of
 * the room's, by any member, threw the others' editors away: their caret, their
 * Undo and the parts they had loaded.
 */
import { isDoNotTrackEnabled, sendErrorBeacon } from "../errors/report-beacon";

const held = new Map<string, number>();

/** While the room may deliver the page's content. Returns the release. */
export function holdPageForPartRoom(pageId: string): () => void {
  held.set(pageId, (held.get(pageId) ?? 0) + 1);
  let released = false;
  return () => {
    if (released) return;
    released = true;
    const count = (held.get(pageId) ?? 1) - 1;
    if (count > 0) held.set(pageId, count);
    else held.delete(pageId);
  };
}

export function pageHeldByPartRoom(pageId: string | null | undefined): boolean {
  return Boolean(pageId && held.has(pageId));
}









export const WHOLE_PAGE_REMOUNTED = "WholePageRemounted";
const REMOUNT_REPORTS_PER_LOAD = 20;
let remountReports = 0;
const TOKEN = /^[a-z0-9_-]{1,32}$/u;

function sinceBucket(ms: number): string {
  if (!Number.isFinite(ms) || ms < 0) return "unknown";
  if (ms < 10_000) return "lt10s";
  if (ms < 60_000) return "lt60s";
  if (ms < 300_000) return "lt5m";
  return "ge5m";
}

export function reportWholePageRemount(remount: {
  pageType: string | null;
  transport: string;
  versioned: boolean;
  sinceWatchMs: number;
}): boolean {
  try {
    if (typeof window === "undefined" || isDoNotTrackEnabled()) return false;
    if ((window as Window & { __docsRemountReportOff?: boolean }).__docsRemountReportOff === true) return false;
    if (remountReports >= REMOUNT_REPORTS_PER_LOAD) return false;
    remountReports += 1;
    const type = remount.pageType && TOKEN.test(remount.pageType) ? remount.pageType : "other";
    const transport = TOKEN.test(remount.transport) ? remount.transport : "other";
    return sendErrorBeacon({
      name: WHOLE_PAGE_REMOUNTED,
      message: `type=${type} transport=${transport} versioned=${remount.versioned ? 1 : 0} since=${sinceBucket(remount.sinceWatchMs)}`,
      digest: type,
      path: "/docs",
      source: "window",
      window_type: "docs",
    });
  } catch {
    return false;
  }
}

/** Test seam. */
export function resetWholePageRemountReportsForTests(): void {
  remountReports = 0;
}

