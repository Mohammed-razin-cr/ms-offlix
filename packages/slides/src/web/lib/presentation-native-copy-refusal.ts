/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createNativeSlideInsertionReceipt, nativeSlideCanDuplicate } from "@mrnote/core/web/lib/presentation-layouts.ts";
import { keptObjectCopySource } from "@mrnote/core/web/lib/presentation-object-degraded.ts";

type RecordValue = Record<string, unknown>;

interface CopyBlock {
  id: string;
  type?: unknown;
  source?: unknown;
}

interface CopySlide {
  id: string;
  blocks: readonly CopyBlock[];
  source?: unknown;
}

export interface PendingPresentationNativeCopy {
  kind: "slide" | "object";
  /** The slide holding the receipt. */
  holderSlideId: string;
  receipt: RecordValue;
  /** The slide the objects were copied from (a slide copy: its original). */
  sourceSlideId: string;
  /** A slide copy: the copy. */
  copiedSlideId?: string;
  /** The copied objects: original block id -> copy's block id. */
  blockIdMap: Record<string, string>;
}

const RECEIPT_KEYS = { slide: "nativeSlideCopies", object: "nativeObjectCopies" } as const;

function record(value: unknown): RecordValue | null {
  return value && typeof value === "object" && !Array.isArray(value) ? (value as RecordValue) : null;
}

function idMap(receipt: RecordValue): Record<string, string> | null {
  const map = record(receipt.modelBlockIdMap);
  if (!map) return null;
  const out: Record<string, string> = {};
  for (const [from, to] of Object.entries(map)) {
    if (!from || typeof to !== "string" || !to) return null;
    out[from] = to;
  }
  return out;
}

/** Every native copy the deck holds unsaved; null when a receipt cannot be read (nothing is guessed). */
export function pendingPresentationNativeCopies(slides: readonly CopySlide[]): PendingPresentationNativeCopy[] | null {
  const pending: PendingPresentationNativeCopy[] = [];
  for (const slide of slides) {
    const source = record(slide.source);
    if (!source) continue;
    for (const kind of ["slide", "object"] as const) {
      const held = source[RECEIPT_KEYS[kind]];
      if (held === undefined) continue;
      if (!Array.isArray(held)) return null;
      for (const raw of held) {
        const receipt = record(raw);
        const map = receipt ? idMap(receipt) : null;
        if (!receipt || !map) return null;
        const target = typeof receipt.targetModelSlideId === "string" ? receipt.targetModelSlideId : undefined;
        if (kind === "slide") {
          if (!target || target === slide.id) return null;
          pending.push({ kind, holderSlideId: slide.id, receipt, sourceSlideId: slide.id, copiedSlideId: target, blockIdMap: map });
        } else {
          const from = typeof receipt.modelSlideId === "string" ? receipt.modelSlideId : slide.id;
          pending.push({ kind, holderSlideId: slide.id, receipt, sourceSlideId: from, blockIdMap: map });
        }
      }
    }
  }
  return pending;
}

function withoutReceipts<T extends CopySlide>(slide: T): T {
  const source = record(slide.source);
  if (!source || (source.nativeSlideCopies === undefined && source.nativeObjectCopies === undefined)) return slide;
  const next = { ...source };
  delete next.nativeSlideCopies;
  delete next.nativeObjectCopies;
  return { ...slide, source: next };
}

/**
 * The deck with each pending native copy kept as a copy made on the page: a copied slide takes the
 * insertion receipt Duplicate Slide gives a slide the package does not copy, and its objects (and
 * copied objects) lose the package provenance they cannot be written with -- an object kept read-only
 * stays kept (`keptObjectCopySource`). Every word and edit made on the copy since stays. Null when a
 * copied slide cannot be made on the page (`nativeSlideCanDuplicate`: notes, comments, or an object
 * other than text, picture, shape or table) or nothing is pending.
 */
export function presentationNativeCopiesMadeOnPage<T extends CopySlide>(slides: readonly T[]): T[] | null {
  const pending = pendingPresentationNativeCopies(slides);
  if (!pending || pending.length === 0) return null;
  const byId = new Map(slides.map((slide) => [slide.id, slide]));
  const replaced = new Map<string, T>();
  for (const copy of pending) {
    const original = byId.get(copy.sourceSlideId);
    const reverse = new Map(Object.entries(copy.blockIdMap).map(([from, to]) => [to, from]));
    const madeHere = (block: T["blocks"][number]) => {
      const rest = { ...block } as unknown as Record<string, unknown>;
      delete rest.source;
      const originalBlock = original?.blocks.find((item) => item.id === reverse.get(block.id));
      const kept = originalBlock ? keptObjectCopySource(originalBlock, original) : null;
      return (kept ? { ...rest, source: kept, locked: true } : rest) as unknown as T["blocks"][number];
    };
    if (copy.kind === "slide") {
      const copied = byId.get(copy.copiedSlideId!);
      if (!copied) continue; // the copy is gone from the deck: only its receipt goes
      const host = original as unknown as Parameters<typeof nativeSlideCanDuplicate>[0] | undefined;
      if (!host || !nativeSlideCanDuplicate(host)) return null;
      const insertion = createNativeSlideInsertionReceipt(host, copied.id, "duplicate");
      if (!insertion) return null;
      replaced.set(copied.id, { ...copied, source: { nativeSlideInsertion: insertion }, blocks: copied.blocks.map(madeHere) } as T);
    } else {
      const holder = replaced.get(copy.holderSlideId) ?? byId.get(copy.holderSlideId)!;
      const copiedIds = new Set(Object.values(copy.blockIdMap));
      replaced.set(holder.id, { ...holder, blocks: holder.blocks.map((block) => (copiedIds.has(block.id) ? madeHere(block) : block)) } as T);
    }
  }
  return slides.map((slide) => withoutReceipts(replaced.get(slide.id) ?? slide));
}

/**
 * The deck without its pending native copies: a copied slide removed, copied objects removed from
 * the slide they landed on, the receipts gone. Every other slide and edit stays as it is. Null when
 * nothing is pending or a receipt cannot be read.
 */
export function withoutPendingPresentationNativeCopies<T extends CopySlide>(slides: readonly T[]): T[] | null {
  const pending = pendingPresentationNativeCopies(slides);
  if (!pending || pending.length === 0) return null;
  const copiedSlides = new Set(pending.flatMap((copy) => (copy.kind === "slide" ? [copy.copiedSlideId!] : [])));
  const copiedBlocks = new Map<string, Set<string>>();
  for (const copy of pending) {
    if (copy.kind !== "object") continue;
    const ids = copiedBlocks.get(copy.holderSlideId) ?? new Set<string>();
    for (const id of Object.values(copy.blockIdMap)) ids.add(id);
    copiedBlocks.set(copy.holderSlideId, ids);
  }
  return slides
    .filter((slide) => !copiedSlides.has(slide.id))
    .map((slide) => {
      const drop = copiedBlocks.get(slide.id);
      const kept = drop ? ({ ...slide, blocks: slide.blocks.filter((block) => !drop.has(block.id)) } as T) : slide;
      return withoutReceipts(kept);
    });
}

/**
 * Whether the refused copy's way out (the save face's note: why, and "Remove the copy and save the rest") stands. It
 * stands while the deck still holds a pending native copy and its save is refused -- refused in this view, or, after
 * the page was closed or reloaded, the refusal the save hook keeps with the draft (its reason, `refusedReason`) --
 * never only the moment of the refusal. A deck whose copies are gone (removed, made on the page, undone) has no way
 * out to offer.
 */
export function presentationNativeCopyRefusalStands(input: {
  slides: readonly CopySlide[];
  refusedHere: boolean;
  saveError: string | null | undefined;
  refusedReason: string;
}): boolean {
  const pending = pendingPresentationNativeCopies(input.slides);
  if (!pending || pending.length === 0) return false;
  return input.refusedHere || input.saveError === input.refusedReason;
}
