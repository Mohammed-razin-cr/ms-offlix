/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// The PDF editor: PdfPageWindow, MR Note's PDF editor, over a local file, in
// the window's browser-only mode (its file and annotations live in this tab).
import { useEffect, useMemo, useState } from "react";
import type { EditorDefinition, EditorProps } from "@mrnote/core";
// The PDF window's own stylesheets (in MR Note the notebook layout imports
// them): its pages, text layer, comments and ribbon chrome.
import "@mrnote/core/web/styles/native-page-window.css";
import "@mrnote/core/web/styles/pdf-viewer.css";

import PdfPageWindow from "./web/components/notebook/contents/PdfPageWindow";
import { GUEST_PDF_NOTEBOOK_ID, type PdfGuestSource } from "./web/components/notebook/contents/pdf/window/guestHost";

export function PdfEditor({ file, registerSave, onSaveRequest }: EditorProps) {
  const [url, setUrl] = useState<string | null>(null);
  useEffect(() => {
    // Allocate the URL only for a committed editor. Suspended or abandoned
    // renders must not leave large PDF blobs alive.
    const source = URL.createObjectURL(new Blob([file.bytes as BlobPart], { type: "application/pdf" }));
    setUrl(source);
    return () => URL.revokeObjectURL(source);
  }, [file.bytes]);
  const guest = useMemo<PdfGuestSource | null>(
    () => url ? ({
      url,
      filename: file.name,
      documentTitle: file.name.replace(/\.pdf$/i, ""),
      onSaveRequest,
    }) : null,
    [file.name, onSaveRequest, url],
  );
  useEffect(() => registerSave(() => ({ name: file.name, type: "application/pdf", bytes: file.bytes })), [file, registerSave]);
  if (!guest) return <div role="status">Loading PDF…</div>;
  return <PdfPageWindow pageId={`pdf-${file.id}`} notebookId={GUEST_PDF_NOTEBOOK_ID} windowId={`window-${file.id}`} guest={guest} />;
}

export const pdfEditor: EditorDefinition = {
  id: "pdf",
  label: "PDF",
  extensions: [".pdf"],
  Component: PdfEditor,
};

export default pdfEditor;
