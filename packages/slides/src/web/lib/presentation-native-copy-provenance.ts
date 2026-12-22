/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
type RecordValue = Record<string, unknown>;

interface ProvenanceBlock {
  id: string;
  type?: unknown;
  source?: unknown;
  blocks?: unknown;
}

interface ProvenanceSlide {
  id: string;
  blocks: readonly unknown[];
  source?: unknown;
}

function withProvenance<T extends { source?: unknown }>(live: T, planned: { source?: unknown }): T {
  const next = { ...live } as T & { source?: unknown };
  if (planned.source === undefined) delete next.source;
  else next.source = planned.source;
  return next;
}

function mergedBlocks(planned: readonly ProvenanceBlock[], live: readonly ProvenanceBlock[]): ProvenanceBlock[] {
  const liveById = new Map(live.map((block) => [block.id, block]));
  return planned.map((plan) => {
    const own = liveById.get(plan.id);
    // An object the plan adds, or one the server reads as another kind: the plan's.
    if (!own || own.type !== plan.type) return plan;
    const next = withProvenance(own, plan);
    // A group's members carry provenance of their own.
    if (Array.isArray(plan.blocks) && Array.isArray(own.blocks)) {
      next.blocks = mergedBlocks(plan.blocks as ProvenanceBlock[], own.blocks as ProvenanceBlock[]);
    } else if (Array.isArray(plan.blocks) !== Array.isArray(own.blocks)) {
      return plan;
    }
    return next;
  });
}

/**
 * The plan's deck (order, slides and objects it adds) with every slide and object the page already holds taken as
 * the page holds it and given the plan's `source`. A slide the page does not hold is the plan's.
 */
export function slidesWithPlanProvenance<T extends ProvenanceSlide>(planned: readonly T[], live: readonly ProvenanceSlide[]): T[] {
  const liveById = new Map(live.map((slide) => [slide.id, slide]));
  return planned.map((plan) => {
    const own = liveById.get(plan.id);
    if (!own) return plan;
    const next = withProvenance(own as unknown as T, plan);
    (next as unknown as RecordValue).blocks = mergedBlocks(plan.blocks as ProvenanceBlock[], own.blocks as ProvenanceBlock[]);
    return next;
  });
}
