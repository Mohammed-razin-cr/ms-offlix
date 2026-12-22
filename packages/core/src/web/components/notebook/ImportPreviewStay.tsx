"use client";



















/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { lazy, Suspense, useLayoutEffect, useRef, useState } from "react";
import { createPortal } from "react-dom";

import { LocalFilePreviewContext } from "../ui/local-file-preview-context";
import type { LocalFilePreviewEntry } from "../../lib/document-import/local-file-preview";

const LocalFilePreviewLayer = lazy(() => import("./LocalFilePreviewLayer"));

export default function ImportPreviewStay({ entry, label }: { readonly entry: LocalFilePreviewEntry; readonly label: string }) {
  const markerRef = useRef<HTMLSpanElement | null>(null);
  const [body, setBody] = useState<HTMLElement | null>(null);
  useLayoutEffect(() => {
    const found = markerRef.current?.closest<HTMLElement>(".wm-body") ?? null;
    if (!found) return;
    // The layer fills the body's box: the body becomes its containing block
    // while it stands, as it was before.
    const before = found.style.position;
    if (getComputedStyle(found).position === "static") found.style.position = "relative";
    setBody(found);
    return () => {
      found.style.position = before;
    };
  }, []);
  return (
    <>
      <span ref={markerRef} hidden data-testid="import-preview-stay-marker" />
      {body
        ? createPortal(
            <div className="import-preview-stay" data-testid="import-preview-stay" style={{ position: "absolute", inset: 0, zIndex: 6 }}>
              <LocalFilePreviewContext.Provider value={null}>
                <Suspense fallback={null}>
                  <LocalFilePreviewLayer entry={entry} label={label} live />
                </Suspense>
              </LocalFilePreviewContext.Provider>
            </div>,
            body,
          )
        : null}
    </>
  );
}
