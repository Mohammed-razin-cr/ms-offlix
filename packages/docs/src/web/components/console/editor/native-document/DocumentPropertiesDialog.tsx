"use client";

/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import {
  OfficeDocumentPropertiesDialog,
  type OfficeDocumentPropertiesField,
} from "@mrnote/core/web/components/office-ribbon/OfficeDocumentPropertiesDialog.tsx";
import {
  MAX_METADATA_FIELD_LENGTH,
  type DocumentMetadata,
} from "@mrnote/core/web/components/console/editor/native-document/documentMetadata.ts";
import type { CustomProperty } from "@mrnote/core/web/components/console/editor/native-document/documentCustomProperties.ts";

/**
 * Word's "<name> Properties" dialog, Summary page (File > Info > Properties
 * > Advanced Properties; Microsoft Support, "View or change the properties
 * for an Office file": Title, Subject, Author, Manager, Company, Category,
 * Keywords and Comments are edited on the Summary tab). The dialog is the
 * Office one (OfficeDocumentPropertiesDialog); this is the Docs adapter.
 *
 * Behaviour reproduced: a modal dialog whose fields start from the
 * document's stored properties; OK writes them all at once (one Undo step),
 * Cancel / Escape / the X leave them as they were. Each is a single line.
 *
 * Only the properties MRAI carries through both DOCX writers and the reader
 * are offered: Title, Subject, Author (`dc:creator`), Company (app.xml),
 * Category and Keywords. Word's Manager and Comments have no carrier in the
 * page model and would be dropped on export, so they are not shown, and the
 * General / Statistics / Contents pages are not reproduced. The
 * cover-page-only properties already on the document (Abstract, Publish
 * Date, company contact details) are kept as they are.
 *
 * The Custom page is Word's: a Name (typed or one of Word's suggestions), a
 * Type (Text, Date, Number, Yes or no) and a Value; Add (Modify when the
 * name is already there) and Delete; the Properties list below. A value
 * that is not of its type is refused with Word's message. A property linked
 * to a bookmark is listed and kept, and can be deleted, not modified.
 */

export type DocumentPropertiesField =
  | "title"
  | "subject"
  | "author"
  | "company"
  | "category"
  | "keywords";

/** Word's Summary page order, less the two fields MRAI cannot store. */
const FIELDS: readonly (readonly [DocumentPropertiesField, string])[] = [
  ["title", "toolbar.documentPropertiesTitle"],
  ["subject", "toolbar.documentPropertiesSubject"],
  ["author", "toolbar.documentPropertiesAuthor"],
  ["company", "toolbar.documentPropertiesCompany"],
  ["category", "toolbar.documentPropertiesCategory"],
  ["keywords", "toolbar.documentPropertiesKeywords"],
];

const DOCUMENT_FIELDS: readonly OfficeDocumentPropertiesField[] = FIELDS.map(([key, labelKey]) => ({
  key,
  labelKey,
  maxLength: MAX_METADATA_FIELD_LENGTH,
}));

export interface DocumentPropertiesDialogProps {
  readonly open: boolean;
  /** The document's name, for the title ("Report Properties"). */
  readonly documentName: string;
  readonly initial: DocumentMetadata;
  /** The document's custom properties (`attrs.customProperties`). */
  readonly initialCustomProperties?: readonly CustomProperty[] | null;
  readonly canEdit: boolean;
  /** `customProperties` is passed only when the Custom page changed them. */
  readonly onApply: (metadata: DocumentMetadata, customProperties?: CustomProperty[]) => void;
  readonly onCancel: () => void;
  readonly returnFocusTarget?: () => HTMLElement | null;
}

export function DocumentPropertiesDialog({
  initial,
  onApply,
  ...rest
}: DocumentPropertiesDialogProps): React.JSX.Element {
  return (
    <OfficeDocumentPropertiesDialog
      {...rest}
      fields={DOCUMENT_FIELDS}
      // The whole bag goes in and comes back (the cover-page-only
      // properties with it), as the Docs dialog always did.
      initial={initial as unknown as Readonly<Record<string, string | undefined>>}
      onApply={(values, customProperties) =>
        onApply(values as unknown as DocumentMetadata, customProperties)
      }
    />
  );
}
