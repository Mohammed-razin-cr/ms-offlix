/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { ReactElement } from "react";

import { useMeasuredLeadingVersion } from "@mrnote/core/web/lib/presentation/measured-leading.ts";

/**
 * Draws its children again, alone, when the browser's half boxes of the faces
 * they use arrive (`measured-leading`, GAP K9f): a static table's cell, whose
 * percentage-spaced lines are led on them, inside a block view that does not
 * itself subscribe -- so a measurement redraws the cells, never every block on
 * the slide. `children` is called on each of its renders.
 */
export function PresentationMeasuredLeadingScope({ children }: { children: () => ReactElement }): ReactElement {
  useMeasuredLeadingVersion();
  return children();
}
