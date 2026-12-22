/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The desktop apps' entry: the app itself (./main), or, when the app starts
 * its own executable again for it, the window checker's process
 * (./vibe-checker-process): one or the other, never both, decided before
 * either is loaded. Both run with the process guards (./process-guards.ts).
 */

import { installProcessGuards } from "./process-guards";
import { CHECKER_PROCESS_FLAG } from "./vibe-checker-process";

// Before anything else of either process: no error of its own ever becomes
// Electron's main-process error dialog (./process-guards.ts).
installProcessGuards();

if (process.argv.includes(CHECKER_PROCESS_FLAG)) {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  (require("./vibe-checker-process") as typeof import("./vibe-checker-process")).runVibeCheckerProcess();
} else {
  // eslint-disable-next-line @typescript-eslint/no-require-imports
  require("./main");
}
