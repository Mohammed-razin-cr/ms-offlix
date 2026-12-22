/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export function pressTargetWithin(surface: Node | null, target: EventTarget | null): EventTarget | null {
  return surface && target instanceof Node && surface.contains(target) ? target : null;
}
