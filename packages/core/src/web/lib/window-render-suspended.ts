"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { createContext, useContext } from "react";








export const WindowRenderSuspendedContext = createContext(false);

export function useWindowRenderSuspended(): boolean {
  return useContext(WindowRenderSuspendedContext);
}

/**
 * The slide miniatures under this provider let go of what they drew (the deck's window is suspended): each tile
 * keeps its size and draws its slide again, nearest the view first, once released is false again.
 */
export const SlideMiniaturesReleasedContext = createContext(false);

/** Pictures under this provider are drawn small (a slide miniature): from their thumbnails, not their originals
 * (lib/page-picture-objects pagePictureThumbnailSrc; M1-2). */
export const SmallPicturesContext = createContext(false);
