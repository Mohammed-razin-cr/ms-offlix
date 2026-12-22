/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { isPendingCopy } from "@mrnote/core/web/lib/deck-pending-copies.ts";
import { isLayoutGraphicOnSlide } from "@mrnote/core/web/lib/presentation-master.ts";
import { isTextEditLocked } from "@mrnote/core/web/lib/presentation-text-case.ts";

export type RoomTextEditRefusal = "preview" | "pending-copy" | "slide-locked" | "design-graphic" | "text-locked" | null;

export function roomTextEditRefusal(input: {
  previewMode: boolean;
  slide: unknown;
  block: unknown;
  slideLock: unknown;
}): RoomTextEditRefusal {
  if (input.previewMode) return "preview";
  if (input.slide && isPendingCopy(input.slide)) return "pending-copy";
  if (input.slideLock) return "slide-locked";
  if (input.block && isLayoutGraphicOnSlide(input.block)) return "design-graphic";
  if (input.block && isTextEditLocked(input.block as Parameters<typeof isTextEditLocked>[0])) return "text-locked";
  return null;
}
