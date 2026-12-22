"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useRef, useState } from "react";

import {
  managedObjectDrawnAs, sameManagedObjectFrame, type ManagedObjectPageFrame, type PdfPageObjectDrawing,
} from "../../../../lib/pdf/managed-object-page-frame";

/** An object of a layer, as the page and the layer stand to it. */
export interface PdfManagedObjectStanding {
  readonly id: string;
  /** Where the saved revision draws it; null when none does. */
  readonly frame: ManagedObjectPageFrame | null;
  /** The layer leaves it to the page: saved as it is, and not in hand. */
  readonly leave: boolean;
  /** Drawn by the file in a way its forms may not say (read back from it). */
  readonly trusted?: boolean;
}

/** How long a saved object is drawn here for a page that does not hold it
 * as a form (an object of a signed file is an annotation). */
const DRAWN_WAIT_MS = 4_000;

/**
 * What a page's canvas holds of a layer's objects, and what it should not.
 *
 * The layer draws an object while it is selected or changed; the page's own
 * drawing of it (or of where it was) is then left out of the page
 * (`onOmit`, lib/pdf/managed-object-page-frame pdfPageOmission), with a
 * white cover over it until it has been. `drawing` is what the canvas shows
 * (undefined: not read, nothing is said).
 */
export function usePdfManagedObjectDrawing({ objects, takenOut, drawing, grows = false, onOmit }: {
  readonly objects: readonly PdfManagedObjectStanding[];
  readonly takenOut?: ReadonlyArray<{ readonly frame: ManagedObjectPageFrame }>;
  readonly drawing: PdfPageObjectDrawing | undefined;
  /** The writer grows the object down past its frame (a table). */
  readonly grows?: boolean;
  /** The frames the page is to be drawn without. */
  readonly onOmit?: (frames: readonly ManagedObjectPageFrame[]) => void;
}) {
  const keyOf = (frame: ManagedObjectPageFrame) => `${frame.x},${frame.y},${frame.width},${frame.height}`;
  /** Every frame a saved revision drew each of this page's objects at. */
  const history = useRef(new Map<string, ManagedObjectPageFrame[]>());
  /** Frames taken as drawn though the page holds no form there. */
  const [settled, setSettled] = useState<ReadonlySet<string>>(() => new Set());
  /** Objects first seen saved: the file had them when it was opened. One
   * made here is first seen before any save, and waits for its drawing. */
  const heldAtFirst = useRef(new Map<string, boolean>());
  /** Frames the page has held as a form: gone from it, they need no cover. */
  const seenForms = useRef<ManagedObjectPageFrame[]>([]);
  for (const { id, frame } of objects) {
    if (!heldAtFirst.current.has(id)) heldAtFirst.current.set(id, frame !== null);
    if (!frame) continue;
    const known = history.current.get(id) ?? [];
    if (!known.some((entry) => sameManagedObjectFrame(entry, frame))) {
      history.current.set(id, [...known.slice(-7), frame]);
    }
  }
  const forms = drawing ? [...drawing.drawn, ...drawing.omitted] : [];
  for (const form of forms) {
    if (!seenForms.current.some((entry) => sameManagedObjectFrame(entry, form))) {
      seenForms.current = [...seenForms.current.slice(-31), form];
    }
  }
  const as = (saved: ManagedObjectPageFrame, drawn: ManagedObjectPageFrame) => managedObjectDrawnAs(saved, drawn, grows);
  const formOf = (frame: ManagedObjectPageFrame) => forms.find((form) => as(frame, form));
  const omitted = (frame: ManagedObjectPageFrame) => drawing?.omitted.some((form) => as(frame, form)) ?? false;

  // An object left to the page whose drawing of it is still to come.
  const isWaiting = (object: PdfManagedObjectStanding): boolean => {
    const { frame } = object;
    if (!frame) return false;
    if (drawing?.drawn.some((form) => as(frame, form))) return false;
    if (omitted(frame)) return true;
    if (object.trusted) return false;
    // Drawn where it was: until the page is drawn again.
    if ((history.current.get(object.id) ?? []).some((entry) => !sameManagedObjectFrame(entry, frame) && formOf(entry))) return true;
    return heldAtFirst.current.get(object.id) !== true && !settled.has(keyOf(frame));
  };
  const unseen = objects.filter((object) => object.leave && object.frame && isWaiting(object) && !omitted(object.frame))
    .map((object) => keyOf(object.frame!)).join(" ");
  useEffect(() => {
    if (!unseen) return;
    const timer = window.setTimeout(() => setSettled((current) => new Set([...current, ...unseen.split(" ")])), DRAWN_WAIT_MS);
    return () => window.clearTimeout(timer);
  }, [unseen]);

  // What the page is to be drawn without: the objects in hand where it draws
  // them, those taken out, and what an earlier revision left -- but nothing
  // it draws for an object left to it.
  const left = objects.filter((object) => object.leave && object.frame).map((object) => object.frame!);
  const known = [...history.current.values()].flat();
  const wanted: ManagedObjectPageFrame[] = [];
  const want = (frame: ManagedObjectPageFrame) => {
    if (!wanted.some((entry) => sameManagedObjectFrame(entry, frame))) wanted.push(frame);
  };
  for (const { frame, leave } of objects) if (frame && !leave) want(formOf(frame) ?? frame);
  for (const { frame } of takenOut ?? []) want(formOf(frame) ?? frame);
  for (const form of forms) {
    if (known.some((entry) => as(entry, form)) && !left.some((entry) => as(entry, form))) want(form);
  }
  const wantedKey = wanted.map(keyOf).join(" ");
  const onOmitRef = useRef(onOmit);
  useEffect(() => { onOmitRef.current = onOmit; });
  useEffect(() => {
    onOmitRef.current?.(wantedKey ? wantedKey.split(" ").map((entry) => {
      const [x, y, width, height] = entry.split(",").map(Number);
      return { x, y, width, height };
    }) : []);
  }, [wantedKey]);

  return {
    /** The page draws it: the layer's own picture of it stands aside. */
    isDrawn: (id: string): boolean => {
      const object = objects.find((entry) => entry.id === id);
      return Boolean(object && object.leave && !isWaiting(object));
    },
    /** What the page still draws that it is to be without (or may: not as
     * a form, in a signed file). */
    covers: wanted.filter((frame) => !omitted(frame) && (!drawing ||
      drawing.drawn.some((form) => sameManagedObjectFrame(form, frame)) ||
      !seenForms.current.some((form) => as(frame, form)))),
  };
}
