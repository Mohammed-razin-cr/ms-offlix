/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Word's custom document properties (File > Properties > Custom; Microsoft
 * Support, "View or change the properties for an Office file"): each has a
 * name, one of four types (Text, Date, Number, Yes or no) and a value, and a
 * DOCPROPERTY field prints it.
 *
 * The model is the Office one, shared with the Presentation editor
 * (lib/office/document-properties.ts); this module keeps the Docs imports.
 */

export {
  CUSTOM_PROPERTY_TYPES,
  MAX_CUSTOM_PROPERTY_NAME,
  MAX_CUSTOM_PROPERTY_VALUE,
  WORD_CUSTOM_PROPERTY_NAMES,
  customPropertyDisplayValue,
  customPropertyValueFromInput,
  normalizeCustomProperties,
  normalizeCustomProperty,
  type CustomProperty,
  type CustomPropertyType,
} from "../../../../lib/office/document-properties";
