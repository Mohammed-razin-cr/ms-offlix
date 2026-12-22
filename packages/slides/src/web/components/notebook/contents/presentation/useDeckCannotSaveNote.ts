/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useCallback, useEffect, useRef, useState } from "react";

import type { OfficeRailNote } from "@mrnote/core/web/components/office-ribbon/OfficeEditorActionRail.tsx";
import { isApiRequestError } from "@mrnote/core/web/lib/api.ts";
import { downloadBlobFile } from "@mrnote/core/web/lib/download-file.ts";
import {
  createPageSaveHold,
  downloadPageSaveHoldPptx,
  saveConflictAsCopy,
  type PageItem,
} from "@mrnote/core/web/lib/notebook-sdk.ts";

/**
 * A deck page that takes no edits any more (its write access withdrawn, its
 * content locked) while this window holds words the server does not: the
 * Message Bar that says so, with what can still be done with them -- a copy
 * in this notebook, or a file. Office says the same of a file it may no
 * longer save ("Save a copy").
 *
 * The words come from one of two places. While only the save was refused they
 * are still in the window. Once the window knows the page is read-only the
 * autosave hands it the saved page back and drops the draft (the hook's
 * fail-closed revert), or they stay on the slide in the room's own document
 * and it says "saved": the body is kept first (`keepWords`, with the copy
 * `useDeckSaveResilience` sets aside) and is what the bar's actions use.
 */

type T = (key: string, values?: Record<string, string>) => string;

interface DeckAutosaveView {
  readonly page: PageItem | null;
  readonly isDirty: boolean;
  readonly getLastSaveFailureCode?: () => string | null;
}

export interface DeckCannotSaveOptions {
  readonly pageId: string;
  readonly enabled: boolean;
  readonly title: string;
  readonly autosave: DeckAutosaveView;
  /** Words of this member's the server has not got, the page read-only (`useDeckSaveResilience`). */
  readonly keptWhileReadOnly: boolean;
  /** The deck's body as it stands now. */
  readonly bodyNow: () => Record<string, unknown> | null;
  /** The body is the whole deck (one held in parts is not). */
  readonly wholeBody: boolean;
  readonly t: T;
  /** A copy was made: open it. */
  readonly onCopied: (copy: PageItem) => void;
  readonly onFailed: (why: "copy" | "copy-no-role" | "download") => void;
}

const fileName = (title: string, extension: string) =>
  `${title.replace(/[\\/:*?"<>|]+/g, " ").replace(/\s+/g, " ").trim() || "page"}.${extension}`;

export function useDeckCannotSaveNote(options: DeckCannotSaveOptions): {
  keepWords: (body: Record<string, unknown>) => void;
  note: OfficeRailNote | undefined;
} {
  const optionsRef = useRef(options);
  optionsRef.current = options;
  const { pageId, enabled, autosave, keptWhileReadOnly, t } = options;
  const [kept, setKept] = useState<{ pageId: string; content: Record<string, unknown> } | null>(null);
  // The server's answer says what this member may still do here (a page's verdict names no notebook role).
  const [noCopy, setNoCopy] = useState(false);
  const [backupOnly, setBackupOnly] = useState(false);
  const busyRef = useRef(false);
  const copyKeyRef = useRef<{ content: Record<string, unknown>; key: string } | null>(null);

  const keepWords = useCallback((content: Record<string, unknown>) => {
    if (optionsRef.current.enabled) setKept({ pageId: optionsRef.current.pageId, content });
  }, []);

  const keptHere = kept?.pageId === pageId ? kept.content : null;
  const refused = enabled && autosave.isDirty && autosave.getLastSaveFailureCode?.() === "page_read_only";
  const stands = enabled && (refused || (keptHere !== null && keptWhileReadOnly));
  useEffect(() => {
    // It can be written again: the words are saved, or offered by the recovered copies' own notice.
    if (!stands) { setBackupOnly(false); setNoCopy(false); }
  }, [stands]);

  const content = useCallback(() => keptHere ?? optionsRef.current.bodyNow(), [keptHere]);

  const copy = useCallback(async () => {
    const body = content();
    if (!body || busyRef.current) return;
    busyRef.current = true;
    const { title, onCopied, onFailed } = optionsRef.current;
    if (copyKeyRef.current?.content !== body) copyKeyRef.current = { content: body, key: crypto.randomUUID() };
    try {
      // The same key for the same body: a press repeated after a lost answer makes no second page.
      onCopied(await saveConflictAsCopy(pageId, { title, content_json: body, idempotency_key: copyKeyRef.current.key }));
    } catch (error) {
      // No role to make a page here with: the file is the way out.
      const noRole = isApiRequestError(error) && (error.status === 403 || error.status === 404);
      if (noRole) setNoCopy(true);
      onFailed(noRole ? "copy-no-role" : "copy");
    } finally {
      busyRef.current = false;
    }
  }, [content, pageId]);

  const download = useCallback(async () => {
    const body = content();
    if (!body || busyRef.current) return;
    busyRef.current = true;
    const { title, onFailed, autosave: view } = optionsRef.current;
    const backup = () => downloadBlobFile(fileName(title, "json"), new Blob([JSON.stringify(body)], { type: "application/json" }));
    try {
      if (backupOnly) {
        if (!backup()) onFailed("download");
        return;
      }
      const hold = await createPageSaveHold(pageId, {
        content_json: body, base_content_version: view.page?.content_version ?? null,
      });
      downloadBlobFile(fileName(title, "pptx"), await downloadPageSaveHoldPptx(pageId, hold.save_hold_id));
    } catch (error) {
      // No deck can be written of it, or not by this member: the button says what it gives from now on.
      if (isApiRequestError(error) && (error.status === 403 || error.status === 404 || error.status === 409)) setBackupOnly(true);
      else onFailed("download");
    } finally {
      busyRef.current = false;
    }
  }, [backupOnly, content, pageId]);

  if (!stands) return { keepWords, note: undefined };
  // Both stand on a page that is read-only, and neither writes to it.
  const downloadAction = {
    readOnlyAllowed: true,
    label: t(backupOnly ? "pages.cannotSaveDownloadBackup" : "pages.cannotSaveDownload"),
    testId: "presentation-cannot-save-download",
    onClick: () => void download(),
  };
  return {
    keepWords,
    note: {
      label: t("pages.cannotSaveNote"),
      testId: "presentation-cannot-save-note",
      intent: "error",
      ...(noCopy || !options.wholeBody
        ? { action: downloadAction }
        : {
            action: { readOnlyAllowed: true, label: t("pages.cannotSaveCopyHere"), testId: "presentation-cannot-save-copy", onClick: () => void copy() },
            secondaryAction: downloadAction,
          }),
    },
  };
}
