/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useRef } from "react";
import type { EditorDefinition, EditorProps } from "@mrnote/core";
import { OFFICE_FORMATS } from "@mrnote/core/office/formats";

import { defaultSlide } from "@mrnote/core/web/lib/presentation/deck-model.ts";

import PresentationWindow from "./web/components/notebook/contents/PresentationWindow";
import { importPptx, exportPptx } from "./formats/pptx";

export const MRSLIDES_TYPE = "mrnote.presentation.v1";
const LOCAL_AUTHOR = { id: "local-author", displayName: "Author" };
const decoder = new TextDecoder();
const encoder = new TextEncoder();
const powerPoint = OFFICE_FORMATS.slides;

type Deck = { type: string; title: string; slides: unknown[] } & Record<string, unknown>;

function stem(name: string): string {
  return name.replace(/\.(mrslides)(\.json)?$|\.[^.]+$/i, "") || "Presentation";
}

export function emptyDeck(title = "Presentation"): Deck {
  return { type: MRSLIDES_TYPE, title, slides: [{ ...defaultSlide(), backgroundColor: "#ffffff" }] };
}

export function deckFromFile(name: string, bytes: Uint8Array): Deck {
  if (name.toLowerCase().endsWith(powerPoint.extension)) return importPptx(stem(name), bytes);
  const parsed = JSON.parse(decoder.decode(bytes)) as Deck;
  if (parsed.type !== MRSLIDES_TYPE || !Array.isArray(parsed.slides)) throw new Error(`${name} is not an MR Note presentation.`);
  return parsed;
}

export function PresentationEditor({ file, registerSave, onSaveRequest, onDirty }: EditorProps) {
  const opened = useRef<Deck | null>(null);
  if (!opened.current) opened.current = deckFromFile(file.name, file.bytes);
  const latest = useRef<Deck>(opened.current);
  useEffect(
    () => registerSave(() => file.name.toLowerCase().endsWith(powerPoint.extension)
      ? { name: file.name, type: powerPoint.mime, bytes: exportPptx(latest.current) }
      : { name: `${stem(file.name)}.mrslides`, type: "application/json", bytes: encoder.encode(`${JSON.stringify(latest.current)}\n`) }),
    [file.name, registerSave],
  );
  return (
    <PresentationWindow
      pageId={`deck-${file.id}`}
      windowId={`window-${file.id}`}
      guestMode
      initialPresentation={opened.current}
      guestCommentActor={LOCAL_AUTHOR}
      onGuestSaveRequest={onSaveRequest}
      onGuestContentChange={(change: { final: Record<string, unknown> }) => {
        latest.current = change.final as Deck;
        onDirty?.();
      }}
    />
  );
}

export const slidesEditor: EditorDefinition = {
  id: "slides",
  label: "Presentation",
  extensions: [".mrslides", ".mrslides.json", powerPoint.extension],
  newFile: () => ({ name: "Presentation.mrslides", bytes: encoder.encode(`${JSON.stringify(emptyDeck())}\n`) }),
  newOfficeFile: () => ({ name: "Presentation.pptx", bytes: exportPptx(emptyDeck()) }),
  Component: PresentationEditor,
};

export default slidesEditor;
