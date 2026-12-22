/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// Where the other people in a file are: a local file has none.

export * from "@mrnote/core/web/__stubs__/lib/collab/place-presence.ts";

const NOBODY: readonly never[] = Object.freeze([]);

export function usePublishPlace(..._args: unknown[]): void {}

export function usePeerPlaces(..._args: unknown[]): readonly never[] {
  return NOBODY;
}
