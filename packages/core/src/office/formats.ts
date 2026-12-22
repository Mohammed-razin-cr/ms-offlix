/*! MR Office - https://mroffice.ai | SPDX-License-Identifier: AGPL-3.0-only */
export const OFFICE_FORMATS = {
  docs: {
    label: "Word",
    extension: ".docx",
    mime: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  },
  sheets: {
    label: "Excel",
    extension: ".xlsx",
    mime: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  },
  slides: {
    label: "PowerPoint",
    extension: ".pptx",
    mime: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  },
} as const;

export type OfficeEditorId = keyof typeof OFFICE_FORMATS;
export const OFFICE_EDITOR_IDS = Object.keys(OFFICE_FORMATS) as OfficeEditorId[];

export function isOfficeFile(name: string): boolean {
  const extension = name.slice(name.lastIndexOf(".")).toLowerCase();
  return OFFICE_EDITOR_IDS.some((id) => OFFICE_FORMATS[id].extension === extension);
}
