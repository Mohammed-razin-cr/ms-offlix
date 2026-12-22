/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// lib/collab/peer-caret-overlay.ts is part of MR Note, not of the open-source editors. This
// stand-in exports what the editors import from it and does nothing; a host
// that has the feature provides it through the host adapter instead.
/* eslint-disable */
import { inertClass, inertComponent, inertFunction, inertHook, inertValue } from "@mrnote/core/host/inert.ts";

export const MAX_DRAWN_CARETS: any = 24;
export type MAX_DRAWN_CARETS = any;
export type PeerCaret = any;
export const PeerCaretOverlay: any = inertClass("lib/collab/peer-caret-overlay.ts#PeerCaretOverlay", false);
export type PeerCaretOverlay = any;
export const publishPeerCarets: any = inertFunction("lib/collab/peer-caret-overlay.ts#publishPeerCarets", "void");
export type publishPeerCarets = any;
export const readPeerCarets: any = inertFunction("lib/collab/peer-caret-overlay.ts#readPeerCarets", "array");
export type readPeerCarets = any;
export const subscribePeerCarets: any = inertFunction("lib/collab/peer-caret-overlay.ts#subscribePeerCarets", "unsubscribe");
export type subscribePeerCarets = any;
