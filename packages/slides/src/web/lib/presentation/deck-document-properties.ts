/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * A deck's File > Info > Properties in the presentation window (GAP #29; reading row 1325): what the page states
 * (`documentProperties` / `customProperties`), what the Properties dialog starts from and what its OK writes. The
 * dialog is the Office one (components/office-ribbon/OfficeDocumentPropertiesDialog); the server writes the file
 * (`pptx/document_properties`).
 */
import type { OfficeDocumentPropertiesField } from "@mrnote/core/web/components/office-ribbon/OfficeDocumentPropertiesDialog.tsx";

/** File > Info > Properties (`documentProperties` / `customProperties`, reading row 1325): the Summary properties
 * the file states (each a string, "" for an empty one) and the custom properties, as the page holds them. */
export interface DeckDocumentProperties {
  readonly properties: Readonly<Record<string, string>>;
  readonly custom: readonly unknown[];
  /** Whether the page states each (a page read before row 1325 that nobody has changed states neither). */
  readonly statedProperties: boolean;
  readonly statedCustom: boolean;
}

export function readDeckDocumentProperties(content: unknown): DeckDocumentProperties {
  const record = content && typeof content === "object" ? (content as Record<string, unknown>) : {};
  const raw = record.documentProperties;
  const properties: Record<string, string> = {};
  if (raw && typeof raw === "object" && !Array.isArray(raw)) {
    for (const [key, value] of Object.entries(raw as Record<string, unknown>)) {
      if (typeof value === "string") properties[key] = value;
    }
  }
  return {
    properties,
    custom: Array.isArray(record.customProperties) ? record.customProperties : [],
    statedProperties: "documentProperties" in record,
    statedCustom: "customProperties" in record,
  };
}




export const DECK_PROPERTY_MAX_CHARS = 32_767;

/** PowerPoint's Advanced Properties > Summary page as Microsoft Support lists it ("View or change the properties
 * for an Office file": Title, Subject, Author, Manager, Company, Category, Keywords, Comments), in its order.
 * Hyperlink base and the Info pane's Status are kept as the file states them, not offered: the slide show does not
 * resolve links against the base, and the status is Mark as Final's. */
export const DECK_PROPERTY_FIELDS: readonly OfficeDocumentPropertiesField[] = [
  { key: "title", labelKey: "toolbar.documentPropertiesTitle", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "subject", labelKey: "toolbar.documentPropertiesSubject", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "author", labelKey: "toolbar.documentPropertiesAuthor", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "manager", labelKey: "toolbar.documentPropertiesManager", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "company", labelKey: "toolbar.documentPropertiesCompany", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "category", labelKey: "toolbar.documentPropertiesCategory", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "keywords", labelKey: "toolbar.documentPropertiesKeywords", maxLength: DECK_PROPERTY_MAX_CHARS },
  { key: "comments", labelKey: "toolbar.documentPropertiesComments", maxLength: DECK_PROPERTY_MAX_CHARS, multiline: true },
];

/** Custom properties Office keeps out of the Custom page's list (an underscore name, a sensitivity label's
 * MSIP_Label_* metadata): kept as the file has them. */
export function deckCustomPropertyHidden(name: string): boolean {
  return name.startsWith("_") || name.startsWith("MSIP_Label_");
}

/** The Properties dialog's first values: the page's own; for a deck that states none (made here, or read before
 * reading row 1325), what its file is written with -- its name as the Title, its creator as the Author. */
export function deckPropertiesSeed(
  deck: DeckDocumentProperties,
  pageTitle: string,
  creatorName: string | null,
): Record<string, string> {
  if (deck.statedProperties) return { ...deck.properties };
  return {
    ...(pageTitle.trim() ? { title: pageTitle.trim() } : {}),
    ...(creatorName ? { author: creatorName } : {}),
  };
}

/** The page's properties after the dialog's OK: every Summary field the dialog started with is written, changed or
 * not (so a deck's first values stay in its file), a field it started without only once something is typed; an
 * edited Comments' line breaks as PowerPoint writes them (CR LF). The properties the dialog does not show keep
 * the page's values. */
export function deckPropertiesAfterOk(
  deck: DeckDocumentProperties,
  seed: Readonly<Record<string, string>>,
  values: Readonly<Record<string, string | undefined>>,
): Record<string, string> {
  const next: Record<string, string> = deck.statedProperties ? { ...deck.properties } : {};
  for (const { key } of DECK_PROPERTY_FIELDS) {
    let value = values[key] ?? "";
    if (key === "comments" && value !== seed.comments) value = value.replace(/\r?\n/g, "\r\n");
    if (key in seed || value !== "") next[key] = value;
    else delete next[key];
  }
  return next;
}
