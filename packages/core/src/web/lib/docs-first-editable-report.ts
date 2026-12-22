/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { reportOfficeExperience } from "./office-experience-report";

const TIME_EDGES_MS: readonly (readonly [number, string])[] = [
  [1000, "0-1"], [2000, "1-2"], [5000, "2-5"], [10000, "5-10"], [20000, "10-20"], [40000, "20-40"], [90000, "40-90"],
];
const STALL_EDGES_MS: readonly (readonly [number, string])[] = [
  [200, "0-0.2"], [500, "0.2-0.5"], [1000, "0.5-1"], [2000, "1-2"], [5000, "2-5"], [10000, "5-10"],
];
const BLOCK_EDGES: readonly (readonly [number, string])[] = [
  [100, "0-100"], [1000, "100-1k"], [5000, "1k-5k"], [20000, "5k-20k"],
];
const PART_EDGES: readonly (readonly [number, string])[] = [[2, "1"], [4, "2-3"], [8, "4-7"], [16, "8-15"]];

/** A tab's first document opened within this long of the navigation is timed from it. */
export const FROM_NAVIGATION_WITHIN_MS = 15_000;
/** The frames watched after the document takes input. */
export const STALL_WATCH_MS = 60_000;

function bucket(value: number, edges: readonly (readonly [number, string])[], over: string): string {
  for (const [edge, label] of edges) if (value < edge) return label;
  return over;
}

export function firstEditableTimeBucket(ms: number): string {
  return bucket(Math.max(0, ms), TIME_EDGES_MS, "90+");
}

export function editableStallBucket(ms: number): string {
  return bucket(Math.max(0, ms), STALL_EDGES_MS, "10+");
}

export function documentBlocksBucket(blocks: number): string {
  return bucket(Math.max(0, blocks), BLOCK_EDGES, "20k+");
}

/** Parts the page is held as; `x` when it is held as parts of a count not known here. */
export function documentPartsBucket(parts: number | null): string {
  if (parts === null || !(parts >= 1)) return "x";
  return bucket(parts, PART_EDGES, "16+");
}

export interface DocsEditableFacts {
  /** Body blocks the document holds (all of it, as far as known). */
  readonly blocks: number;
  /** Parts the page is held as: 1 for a whole document, null when held as parts (or not known yet). */
  readonly parts: number | null;
}

interface Opening {
  readonly startedAt: number;
  fresh: boolean;
  reported: boolean;
}

const openings = new Map<string, Opening>();
const importsStarted = new Map<string, number>();
let tabHadDocument = false;

const clock = (): number => (typeof performance !== "undefined" ? performance.now() : Date.now());

/** A file was taken for import (its local preview made): a page coming of it is timed from here. */
export function noteDocsImportStarted(entryId: string, now = clock()): void {
  if (!importsStarted.has(entryId)) importsStarted.set(entryId, now);
  if (importsStarted.size > 50) importsStarted.delete(importsStarted.keys().next().value as string);
}

/**
 * A window began to show document `key` (a page id, or for an import's
 * first-pages preview the import's entry id, until the page exists). The
 * first call for a key sets its start.
 */
export function docsOpenStarted(key: string, options: { importEntryId?: string | null } = {}, now = clock()): void {
  if (!key || openings.has(key)) return;
  const imported = options.importEntryId ? importsStarted.get(options.importEntryId) : undefined;
  const startedAt = imported !== undefined ? imported : !tabHadDocument && now < FROM_NAVIGATION_WITHIN_MS ? 0 : now;
  tabHadDocument = true;
  openings.set(key, { startedAt, fresh: imported !== undefined, reported: false });
  if (openings.size > 200) openings.delete(openings.keys().next().value as string);
}

/**
 * The page `pageId` came of the import `entryId`: its opening is that
 * import's -- already counted when the first-pages preview took input first
 * (one import, one count), else timed from when the file was taken.
 */
export function docsOpeningIsImport(pageId: string, entryId: string): void {
  const started = importsStarted.get(entryId);
  if (!pageId || started === undefined) return;
  if (openings.get(pageId)?.reported) return;
  const preview = openings.get(entryId);
  openings.set(pageId, { startedAt: started, fresh: true, reported: Boolean(preview?.reported) });
  tabHadDocument = true;
}

type StallWatch = (onDone: (longestMs: number) => void) => void;

/** The longest frame of the next 60 s, from the browser's frame timing. */
const watchFrames: StallWatch = (onDone) => {
  let longest = 0;
  let observer: PerformanceObserver | null = null;
  try {
    const supported = typeof PerformanceObserver !== "undefined" ? PerformanceObserver.supportedEntryTypes ?? [] : [];
    const type = supported.includes("long-animation-frame") ? "long-animation-frame" : supported.includes("longtask") ? "longtask" : null;
    if (type) {
      observer = new PerformanceObserver((list) => {
        for (const entry of list.getEntries()) longest = Math.max(longest, entry.duration);
      });
      observer.observe({ type, buffered: false });
    }
  } catch {
    observer = null;
  }
  setTimeout(() => {
    try {
      observer?.disconnect();
    } catch {
      // nothing to stop
    }
    onDone(Math.round(longest));
  }, STALL_WATCH_MS);
};

/**
 * Document `key` takes input now. The first time for a key whose opening was
 * noted: `DocsFirstEditable` goes out, and the frames of the next 60 s are
 * watched for `DocsEditableStall`. Returns the first code, or null. Never throws.
 */
export function docsBecameEditable(key: string, facts: DocsEditableFacts, now = clock(), watch: StallWatch = watchFrames): string | null {
  try {
    const opening = key ? openings.get(key) : undefined;
    if (!opening || opening.reported) return null;
    opening.reported = true;
    const tail = `b${documentBlocksBucket(facts.blocks)}.p${documentPartsBucket(facts.parts)}.${opening.fresh ? "fresh" : "open"}`;
    const code = `t${firstEditableTimeBucket(now - opening.startedAt)}.${tail}`;
    reportOfficeExperience("first_editable", { pageId: key, pageType: "document", code });
    const stallTail = `b${documentBlocksBucket(facts.blocks)}.${opening.fresh ? "fresh" : "open"}`;
    watch((longest) => {
      reportOfficeExperience("editable_stall", { pageId: key, pageType: "document", code: `s${editableStallBucket(longest)}.${stallTail}` });
    });
    return code;
  } catch {
    return null;
  }
}

/** Test seam. */
export function resetDocsFirstEditableForTest(): void {
  openings.clear();
  importsStarted.clear();
  tabHadDocument = false;
}
