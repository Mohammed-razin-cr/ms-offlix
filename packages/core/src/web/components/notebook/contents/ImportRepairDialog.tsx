"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useMemo, useState } from "react";

import ConfirmDialog from "../../ui/ConfirmDialog";
import { importRepairLine, importRepairsFingerprint, type ImportRepair, type ImportRepairAction } from "../../../lib/import-repairs";

const REPAIRS_SHOWN_PREFIX = "mrai:import-repairs-shown:";

/**
 * The repair report of a file the import had to repair to open (the server's
 * open-and-repair: what was repaired or removed), shown the first time its
 * page is opened. Office says so when it repairs a damaged file ("Open and
 * Repair might be able to recover your file", Microsoft Support, "Open a
 * document after a file corruption error"); here the import repairs without
 * asking, and this is where the person is told. Closed once per report on
 * this browser. One dialog for every editor: the workbook's and the deck's
 * differ only in the words handed in.
 */
export default function ImportRepairDialog({
  pageId,
  repairs,
  title,
  headline = null,
  body,
  closeLabel,
  actionLabel,
  controlId,
}: {
  pageId: string;
  repairs: readonly ImportRepair[];
  title: string;
  /** What was repaired, in one sentence (`importRepairHeadlineIn`): read first, the list below it. */
  headline?: string | null;
  body: string;
  closeLabel: string;
  actionLabel: (action: ImportRepairAction) => string;
  /** The dialog's control id, and the test id of its list. */
  controlId: string;
}) {
  const fingerprint = repairs.length ? importRepairsFingerprint(repairs) : null;
  const [closed, setClosed] = useState<string | null>(null);
  const seen = useMemo(() => {
    if (!fingerprint || !pageId) return true;
    try {
      return window.localStorage.getItem(`${REPAIRS_SHOWN_PREFIX}${pageId}`) === fingerprint;
    } catch {
      return false;
    }
  }, [fingerprint, pageId]);
  const open = Boolean(fingerprint) && !seen && closed !== fingerprint;
  const close = () => {
    setClosed(fingerprint);
    try {
      if (fingerprint) window.localStorage.setItem(`${REPAIRS_SHOWN_PREFIX}${pageId}`, fingerprint);
    } catch {
      // shown again next time
    }
  };
  return (
    <ConfirmDialog
      open={open}
      acknowledgeOnly
      title={title}
      confirmLabel={closeLabel}
      controlId={controlId}
      body={
        <>
          {headline ? (
            <p data-testid={`${controlId}-headline`} style={{ marginBottom: 8, fontWeight: 600 }}>{headline}</p>
          ) : null}
          <p style={{ marginBottom: 8 }}>{body}</p>
          <ul data-testid={controlId} style={{ margin: 0, paddingInlineStart: 20, maxHeight: 240, overflow: "auto" }}>
            {repairs.map((repair, index) => (
              <li key={index} data-repair-action={repair.action}>
                {importRepairLine(repair, actionLabel(repair.action))}
              </li>
            ))}
          </ul>
        </>
      }
      onConfirm={close}
      onCancel={close}
    />
  );
}
