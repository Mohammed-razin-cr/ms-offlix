"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useEffect, useMemo, useState } from "react";
import type { Editor } from "@tiptap/react";

import type { OfficeReviewerFilterControl } from "../../../office-comments/OfficeCommentsPane";
import {
  listReviewers,
  readHiddenReviewers,
  readMarkupView,
  type TrackedChangeMarkupFilter,
} from "./trackChangesExtension";

type RuntimeEditor = Editor & {
  on?: (event: "transaction", handler: () => void) => void;
  off?: (event: "transaction", handler: () => void) => void;
};

const NO_HIDDEN: readonly string[] = [];

function liveHidden(editor: Editor | null): readonly string[] {
  if (!editor || editor.isDestroyed) return NO_HIDDEN;
  try {
    return readHiddenReviewers(editor.state);
  } catch {
    return NO_HIDDEN;
  }
}

function liveFilter(editor: Editor | null): TrackedChangeMarkupFilter {
  if (!editor || editor.isDestroyed) return "all";
  try {
    return readMarkupView(editor.state).filter;
  } catch {
    return "all";
  }
}

function liveCommentsShown(editor: Editor | null): boolean {
  if (!editor || editor.isDestroyed) return true;
  try {
    return readMarkupView(editor.state).commentsShown;
  } catch {
    return true;
  }
}

/**
 * Show Markup > Specific People for a Docs pane: the reviewers this editor
 * session hides (trackChanges plugin state, never the document's) and the
 * shared filter row's control that changes them. Also Show Markup >
 * Comments, which a Comments pane follows.
 */
export function useDocumentReviewerFilter(
  editor: Editor | null,
  labels: { label: string; allLabel: string; withoutName: string },
): {
  hidden: readonly string[];
  filter: TrackedChangeMarkupFilter;
  commentsShown: boolean;
  control: OfficeReviewerFilterControl | null;
} {
  const [hidden, setHidden] = useState(() => liveHidden(editor));
  const [filter, setFilter] = useState(() => liveFilter(editor));
  const [commentsShown, setCommentsShown] = useState(() => liveCommentsShown(editor));
  useEffect(() => {
    const runtime = editor as RuntimeEditor | null;
    const refresh = () => {
      setHidden(liveHidden(editor));
      setFilter(liveFilter(editor));
      setCommentsShown(liveCommentsShown(editor));
    };
    refresh();
    if (!runtime || typeof runtime.on !== "function" || typeof runtime.off !== "function") return;
    runtime.on("transaction", refresh);
    return () => runtime.off?.("transaction", refresh);
  }, [editor]);
  const { label, allLabel, withoutName } = labels;
  const reviewers = useCallback(() => {
    if (!editor || editor.isDestroyed) return [];
    return listReviewers(editor.state).map((key) => ({ key, label: key || withoutName }));
  }, [editor, withoutName]);
  const control = useMemo<OfficeReviewerFilterControl | null>(
    () =>
      editor
        ? {
            reviewers,
            hidden,
            label,
            allLabel,
            onChange: (next) => {
              if (!editor.isDestroyed) editor.commands.setHiddenReviewers(next);
            },
          }
        : null,
    [allLabel, editor, hidden, label, reviewers],
  );
  return { hidden, filter, commentsShown, control };
}
