/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { isDoNotTrackEnabled, sendErrorBeacon } from "../errors/report-beacon";















export const CONFLICT_MERGE_OUTCOME = "ConflictMergeOutcome";
const REPORTS_PER_LOAD = 20;
let reports = 0;

export type ConflictMergeOutcome = {
  /** unchanged: the draft held nothing the view lacked; merged: written into the view; refused: blocks twice, nothing written. */
  outcome: "unchanged" | "merged" | "refused";
  conflicts: number;
  /** The merged body has more blocks than the view it was merged into. */
  grew: boolean;
  partialView: boolean;
};

export function conflictMergeReportMessage(merge: ConflictMergeOutcome): string {
  const conflicts = Number.isFinite(merge.conflicts) && merge.conflicts > 0 ? Math.min(Math.floor(merge.conflicts), 9) : 0;
  const keptBoth = conflicts > 0 && merge.grew;
  return `outcome=${merge.outcome} conflicts=${conflicts} keptBoth=${keptBoth ? 1 : 0} grew=${merge.grew ? 1 : 0} partial=${merge.partialView ? 1 : 0}`;
}

export function reportConflictMergeOutcome(merge: ConflictMergeOutcome): boolean {
  try {
    if (typeof window === "undefined" || isDoNotTrackEnabled()) return false;
    if ((window as Window & { __docsConflictMergeReportOff?: boolean }).__docsConflictMergeReportOff === true) return false;
    if (reports >= REPORTS_PER_LOAD) return false;
    reports += 1;
    return sendErrorBeacon({
      name: CONFLICT_MERGE_OUTCOME,
      message: conflictMergeReportMessage(merge),
      digest: merge.outcome,
      path: "/docs",
      source: "window",
      window_type: "docs",
    });
  } catch {
    return false;
  }
}

/** Test seam. */
export function resetConflictMergeReportsForTests(): void {
  reports = 0;
}
