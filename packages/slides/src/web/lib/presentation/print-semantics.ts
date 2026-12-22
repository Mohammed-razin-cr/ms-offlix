/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * What a printed deck's page tells assistive technology, so the PDF's structure tags (Save as PDF > Options >
 * Document structure tags for accessibility, GAP 16 commit 2b) are PowerPoint's: Chromium's tagged PDF follows the
 * page's accessibility tree, and the server (`app/services/pdf_structure.py`) names its elements as PowerPoint does.
 *
 * Truth office-truth/probes/pdf-2b and "PowerPoint PDF Accessibility" (learn.microsoft.com):
 * - each slide is one element (`role="article"`, named Slide); a sheet holding it is not;
 * - a text box or a shape with words is one (`role="group"`, named Textbox), its title placeholder's rows headings --
 *   H1 on the deck's first slide, a section's first slide or a Title / Section Header slide, H2 elsewhere -- its
 *   bulleted rows a list, its other rows paragraphs;
 * - a shape with no words and no alternative text is a Figure with an empty Alt (one with alt text names it);
 * - a decorative object, what a slide shows of its layout or master, its header and footer and its comments are
 *   not tagged (aria-hidden).
 * Print only: the editor and the show keep their own accessibility.
 */

import { createContext } from "react";

import { resolveSlideNativeLayout } from "@mrnote/core/web/lib/presentation-master.ts";
import type { SlideMaster } from "@mrnote/core/web/lib/presentation-master.ts";

export interface PresentationPrintSemantics {
  /** The heading level of this slide's title placeholder rows. */
  readonly headingLevel: 1 | 2;
  /** The deck's language (primary subtag, `presentationDeckLanguage`): a run in another states its own (`lang`),
   * which the PDF's structure keeps as a Span with /Lang, as PowerPoint's. */
  readonly language?: string;
}

/** The primary subtag of a language tag ("fr-FR" -> "fr"), or "" for none. */
export function primaryLanguage(tag: unknown): string {
  if (typeof tag !== "string") return "";
  const primary = tag.trim().split(/[-_]/, 1)[0]?.toLowerCase() ?? "";
  return /^[a-z]{2,8}$/.test(primary) ? primary : "";
}

/** A deck's default languages as its import read them (`pptx/default_languages`, the page's `defaultLanguages`):
 * the presentation's default text style's, the master's title and body styles'. */
export interface PresentationDefaultLanguages {
  readonly deck?: string;
  readonly title?: string;
  readonly body?: string;
}

const NOT_A_RUN = ["runs", "paragraphs", "type", "rows", "cells", "blocks"] as const;
const TITLE_STYLE_PLACEHOLDERS = new Set(["title", "ctrTitle"]);

/** The deck's language as its PDF's /Lang states it (`app/services/pdf_structure.deck_language`, one rule): the
 * proofing language most of its words are in, its primary subtag. A run stating none is in its text style's
 * language -- a title placeholder's the master's title style's, another placeholder's its body style's, a text
 * box's the presentation's default -- and only when the deck states none, in `fallback` (the reader's). */
export function presentationDeckLanguage(
  slides: readonly unknown[],
  fallback?: string,
  defaults?: PresentationDefaultLanguages | null,
): string {
  const stated = (value: unknown): string => (typeof value === "string" ? value.trim() : "");
  const deckDefault = stated(defaults?.deck) || stated(fallback);
  const counts = new Map<string, number>();
  const walk = (value: unknown, unmarked: string, depth: number): void => {
    if (depth > 40 || !value || typeof value !== "object") return;
    if (Array.isArray(value)) {
      for (const item of value) walk(item, unmarked, depth + 1);
      return;
    }
    const record = value as Record<string, unknown>;
    const placeholder = stated(record.placeholderType) || stated(record.placeholder);
    if (placeholder) {
      unmarked = (TITLE_STYLE_PLACEHOLDERS.has(placeholder) ? stated(defaults?.title) : stated(defaults?.body)) || deckDefault;
    }
    const style = record.style as { proofingLanguage?: unknown } | undefined;
    if (style && typeof style === "object" && typeof record.text === "string" && !NOT_A_RUN.some((key) => key in record)) {
      const key = stated(style.proofingLanguage) || unmarked;
      if (key) counts.set(key, (counts.get(key) ?? 0) + record.text.length);
    }
    for (const item of Object.values(record)) walk(item, unmarked, depth + 1);
  };
  walk(slides, deckDefault, 0);
  let chosen = fallback ?? "";
  let best = -1;
  for (const [language, count] of counts) {
    if (count > best || (count === best && language > chosen)) {
      chosen = language;
      best = count;
    }
  }
  return primaryLanguage(chosen);
}

/** A run's jump to a slide as the print writes it: a URI the export turns into a link to that slide's page
 * (`app/services/pdf_structure._resolve_slide_links`, PowerPoint's explicit destination). Not an in-page anchor: in a
 * deck printed in parts the slide is in another part, where Chromium writes no link to an anchor it cannot find. */
export function presentationPrintSlideLink(slideId: string): string {
  return `mrai-slide:${encodeURIComponent(slideId)}`;
}

/** Set by the print page for each slide it draws; null everywhere else. */
export const PresentationPrintSemanticsContext = createContext<PresentationPrintSemantics | null>(null);




export const PresentationPrintFigureContext = createContext<{ readonly label: string } | null>(null);

/** A text body's rows' role in print: the title placeholder's heading level, else 0 (paragraphs and lists). */
export const PresentationPrintHeadingContext = createContext<0 | 1 | 2>(0);

/** The object type PowerPoint appends to a Figure's Alt ("alt text (object type)", "PowerPoint PDF Accessibility";
 * truth pdf-2b: an oval's "Green circle probe (Oval)"), by MRAI's shape kind: PowerPoint's English names for its
 * shapes (the names it gives a new one). A kind not listed gets no suffix. */
const POWERPOINT_OBJECT_TYPES: Readonly<Record<string, string>> = {
  rectangle: "Rectangle",
  rect: "Rectangle",
  ellipse: "Oval",
  oval: "Oval",
  circle: "Oval",
  "rounded-rectangle": "Rectangle: Rounded Corners",
  roundrect: "Rectangle: Rounded Corners",
  triangle: "Isosceles Triangle",
  "right-triangle": "Right Triangle",
  righttriangle: "Right Triangle",
  rttriangle: "Right Triangle",
  diamond: "Diamond",
  hexagon: "Hexagon",
  octagon: "Octagon",
};

/** A figure's Alt as PowerPoint writes it: the alt text and its object type. */
export function presentationPrintFigureAlt(alt: string, kind: "picture" | string | undefined): string {
  if (!alt) return "";
  const type = kind === "picture" ? "Picture" : kind ? POWERPOINT_OBJECT_TYPES[kind.trim().toLowerCase()] : undefined;
  return type ? `${alt} (${type})` : alt;
}

const HEADER_FOOTER_PLACEHOLDERS = new Set(["dt", "ftr", "sldNum", "hdr"]);
const TITLE_PLACEHOLDERS = new Set(["title", "ctrTitle"]);
const H1_LAYOUTS = new Set(["title", "section-header"]);

function placeholderOf(block: Record<string, unknown>): string {
  for (const key of ["placeholderType", "placeholder", "role"] as const) {
    const value = block[key];
    if (typeof value === "string" && value.trim()) return value.trim();
  }
  return "";
}

/** The heading level of a slide's title: 1 on the deck's first slide, a section's first slide, or a slide on the
 * Title Slide or Section Header layout; 2 elsewhere. */
export function presentationPrintHeadingLevel(
  slide: { readonly id?: unknown; readonly layout?: unknown },
  deckIndex: number,
  sectionStarts: ReadonlySet<string>,
  masters?: readonly SlideMaster[],
): 1 | 2 {
  if (deckIndex === 0) return 1;
  if (typeof slide.id === "string" && sectionStarts.has(slide.id)) return 1;
  const layout =
    (resolveSlideNativeLayout(slide as never, masters ?? [])?.builtInLayoutId as string | undefined) ??
    (typeof slide.layout === "string" ? slide.layout : "");
  return H1_LAYOUTS.has(layout) ? 1 : 2;
}

export interface PresentationPrintBlockSemantics {
  /** Not tagged at all. */
  readonly hidden: boolean;
  /** The block's own role: a text box (group), a figure (img), or none (its contents speak). */
  readonly role?: "group" | "img";
  /** A figure's Alt: the alt text, or empty. */
  readonly label?: string;
  /** The heading level of its rows (a title placeholder), else 0. */
  readonly heading: 0 | 1 | 2;
}

function hasWords(block: Record<string, unknown>): boolean {
  if (typeof block.text === "string" && block.text.trim()) return true;
  const paragraphs = block.paragraphs;
  return Array.isArray(paragraphs) && paragraphs.some((row) => typeof (row as { text?: unknown })?.text === "string" && (row as { text: string }).text.trim() !== "");
}

/** How the print page tells a block's semantics (see the module's note). */
export function presentationPrintBlockSemantics(
  block: Record<string, unknown>,
  semantics: PresentationPrintSemantics,
  decorative: boolean,
): PresentationPrintBlockSemantics {
  const source = block.source && typeof block.source === "object" ? (block.source as Record<string, unknown>) : {};
  const placeholder = placeholderOf(block);
  if (
    decorative ||
    block.decorative === true ||
    source.inheritedFrom === "layout" ||
    source.inheritedFrom === "master" ||
    HEADER_FOOTER_PLACEHOLDERS.has(placeholder)
  ) {
    return { hidden: true, heading: 0 };
  }
  const heading = TITLE_PLACEHOLDERS.has(placeholder) ? semantics.headingLevel : 0;
  const alt = typeof block.alt === "string" ? block.alt.trim() : "";
  if (block.type === "text") return { hidden: false, role: "group", heading };
  if (block.type === "image") {
    return { hidden: false, role: "img", label: presentationPrintFigureAlt(alt, "picture"), heading: 0 };
  }
  if (block.type === "shape") {
    if (alt) {
      const kind = typeof block.shape === "string" ? block.shape : undefined;
      return { hidden: false, role: "img", label: presentationPrintFigureAlt(alt, kind), heading: 0 };
    }
    return hasWords(block) ? { hidden: false, role: "group", heading } : { hidden: false, role: "img", label: "", heading: 0 };
  }
  return { hidden: false, heading: 0 };
}
