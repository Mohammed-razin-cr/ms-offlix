"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Notes Page view > right-click > Notes Layout (GAP 15 commit 3b; Microsoft Support, "Fix broken notes pages in
 * PowerPoint"): Reapply master puts the page's slide image and notes back where the notes master has them; Slide
 * image and Body keep or take away those placeholders on this page ("If you uncheck Body, any notes on that slide
 * will be lost" -- Undo brings them back). Per page. The same dialog frame as Master Layout
 * (`PresentationMasterLayoutDialog`, `OfficeDialogShell`).
 */

import { useRef, useState, type RefObject } from "react";

import { OfficeDialogShell } from "@mrnote/core/web/components/office-ribbon/OfficeDialogShell.tsx";
import { officeDialogParts } from "@mrnote/core/web/components/office-ribbon/officeDialogChrome.tsx";

export interface PresentationNotesLayoutDialogLabels {
  readonly title: string;
  readonly reapplyMaster: string;
  readonly slideImage: string;
  readonly body: string;
  readonly bodyWarning: string;
  readonly ok: string;
  readonly cancel: string;
}

export interface PresentationNotesLayoutChoice {
  readonly reapplyMaster: boolean;
  readonly slideImage: boolean;
  readonly body: boolean;
}

export function PresentationNotesLayoutDialog({
  labels,
  slideImageOn,
  bodyOn,
  hasNotes,
  onApply,
  onCancel,
  returnFocusRef,
}: {
  labels: PresentationNotesLayoutDialogLabels;
  /** Whether the page holds its slide image / notes now (the boxes start checked as the page is). */
  slideImageOn: boolean;
  bodyOn: boolean;
  /** Whether the page has notes a cleared Body would take away (its warning is shown then). */
  hasNotes: boolean;
  onApply: (choice: PresentationNotesLayoutChoice) => void;
  onCancel: () => void;
  returnFocusRef?: RefObject<HTMLElement | null>;
}) {
  const [choice, setChoice] = useState<PresentationNotesLayoutChoice>({
    reapplyMaster: false,
    slideImage: slideImageOn,
    body: bodyOn,
  });
  const firstRef = useRef<HTMLInputElement | null>(null);
  const row = (key: keyof PresentationNotesLayoutChoice, label: string, ref?: RefObject<HTMLInputElement | null>) => (
    <label style={{ display: "flex", alignItems: "center", gap: 8 }}>
      <input
        ref={ref}
        type="checkbox"
        checked={choice[key]}
        onChange={(event) => setChoice((current) => ({ ...current, [key]: event.target.checked }))}
        data-testid={`presentation-notes-layout-${key}`}
      />
      {label}
    </label>
  );
  return (
    <OfficeDialogShell
      open
      description=""
      title={labels.title}
      defaultActionLabel={labels.ok}
      cancelActionLabel={labels.cancel}
      onDefaultAction={() => onApply(choice)}
      onCancel={onCancel}
      initialFocusRef={firstRef}
      returnFocusRef={returnFocusRef}
      testIdPrefix="presentation-notes-layout"
      className="sm:max-w-[320px]"
    >
      <div className={officeDialogParts.field}>
        {row("reapplyMaster", labels.reapplyMaster, firstRef)}
        {row("slideImage", labels.slideImage)}
        {row("body", labels.body)}
        {hasNotes && bodyOn && !choice.body ? (
          <p role="status" data-testid="presentation-notes-layout-body-warning">
            {labels.bodyWarning}
          </p>
        ) : null}
      </div>
    </OfficeDialogShell>
  );
}
