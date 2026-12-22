"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { memo, useEffect, useState } from "react";
import { useTranslations } from "@mrnote/core/host/next-intl.tsx";

/**
 * A large workbook opened from its sheets' first rows while the rest is read
 * (lib/spreadsheet/progressive-import): a small status over the grid saying
 * how many rows are still on their way, or that their read is being tried
 * again. It rises in, says "all rows are in" when the workbook is whole and
 * fades away. Nothing to click: the window takes the rest by itself.
 */
type Phase = "loading" | "done" | "leaving" | "gone";

const DONE_SHOWN_MS = 1_400;
const FADE_MS = 220;

export const SpreadsheetImportProgress = memo(function SpreadsheetImportProgress({
  loading,
  rows,
  retrying,
}: {
  loading: boolean;
  rows: number;
  retrying: boolean;
}) {
  const t = useTranslations("console-notebooks");
  const [phase, setPhase] = useState<Phase>(loading ? "loading" : "gone");
  useEffect(() => {
    if (loading) {
      setPhase("loading");
      return;
    }
    let leave: ReturnType<typeof setTimeout> | null = null;
    let gone: ReturnType<typeof setTimeout> | null = null;
    setPhase((previous) => (previous === "gone" ? "gone" : "done"));
    leave = setTimeout(() => {
      setPhase((previous) => (previous === "gone" ? "gone" : "leaving"));
      gone = setTimeout(() => setPhase("gone"), FADE_MS);
    }, DONE_SHOWN_MS);
    return () => {
      if (leave) clearTimeout(leave);
      if (gone) clearTimeout(gone);
    };
  }, [loading]);
  if (phase === "gone") return null;
  const message = phase === "loading"
    ? retrying
      ? t("spreadsheet.progressiveImport.retrying")
      : t("spreadsheet.progressiveImport.importing", { count: rows })
    : t("spreadsheet.progressiveImport.done");
  return (
    // Placed by the outer box; the inner one rises in (office-pop-in animates
    // `transform`, which would undo the centring if both were one box).
    <div
      style={{
        position: "absolute",
        bottom: 40,
        left: "50%",
        zIndex: 55,
        transform: "translateX(-50%)",
        pointerEvents: "none",
      }}
    >
      <div
        role="status"
        aria-live="polite"
        className="office-pop-in"
        data-testid="spreadsheet-import-progress"
        data-import-phase={phase}
        style={{
          display: "flex",
          alignItems: "center",
          gap: 8,
          maxWidth: 360,
          padding: "7px 12px",
          fontSize: 12,
          color: "var(--text, #111827)",
          background: "var(--surface, #ffffff)",
          border: "1px solid var(--border, #e5e7eb)",
          borderRadius: 999,
          boxShadow: "0 6px 20px rgba(0,0,0,0.14)",
          opacity: phase === "leaving" ? 0 : 1,
          marginTop: phase === "leaving" ? 6 : 0,
          transition: `opacity ${FADE_MS}ms ease, margin-top ${FADE_MS}ms ease`,
        }}
      >
        <span
          aria-hidden="true"
          className={phase === "loading" ? "office-pending-rows" : undefined}
          style={{
            flex: "0 0 auto",
            width: 28,
            height: 4,
            borderRadius: 999,
            backgroundColor: phase === "loading"
              ? "color-mix(in srgb, var(--text, #111827) 8%, transparent)"
              : "var(--console-accent-strong, #0a7d72)",
            transition: "background-color 200ms ease",
          }}
        />
        <span>{message}</span>
      </div>
    </div>
  );
});
