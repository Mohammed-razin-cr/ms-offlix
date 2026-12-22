/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The labels of Insert > Symbol (OfficeSymbolDialog) in the PDF editor: the
 * page's own lines (PdfNativeListTextEditDialog) and a text box made in
 * the window (PdfPageWindow) open the same dialog with the same words.
 */
import type { ComponentProps } from "react";

import type { OfficeSymbolDialog } from "@mrnote/core/web/components/office-ribbon/OfficeSymbolDialog.tsx";

// A next-intl translator of either namespace (its keys typed or not): taken
// as a method, so a narrower key type is accepted.
type Translate = {
  translate(key: string, values?: Record<string, string | number>): string;
}["translate"];

export function pdfSymbolDialogLabels(
  translate: Translate,
): ComponentProps<typeof OfficeSymbolDialog>["labels"] {
  return {
    title: translate("toolbar.symbolDialogTitle"),
    close: translate("toolbar.dialogClose"),
    symbolsTab: translate("toolbar.symbolTabSymbols"),
    specialCharactersTab: translate("toolbar.symbolTabSpecial"),
    fontLabel: translate("toolbar.symbolFontLabel"),
    normalText: translate("toolbar.symbolNormalText"),
    latinFontsGroup: translate("toolbar.symbolLatinFonts"),
    cjkFontsGroup: translate("toolbar.symbolCjkFonts"),
    symbolFontsGroup: translate("toolbar.symbolSymbolFonts"),
    grid: translate("toolbar.symbolGrid"),
    recent: translate("toolbar.symbolRecent"),
    characterColumn: translate("toolbar.symbolCharacterColumn"),
    shortcutColumn: translate("toolbar.symbolShortcutColumn"),
    shortcutLabel: translate("toolbar.symbolShortcutLabel"),
    shortcutNone: translate("toolbar.symbolShortcutNone"),
    autoCorrect: translate("toolbar.symbolAutoCorrect"),
    shortcutKey: translate("toolbar.symbolShortcutKey"),
    cancel: translate("toolbar.dialogClose"),
    insert: translate("toolbar.symbolInsertAction"),
    readout: (values) => translate("toolbar.symbolReadout", values),
    specialCharacterName: (id) =>
      translate(`toolbar.symbolSpecial_${id}`),
    subset: translate("toolbar.symbolSubset"),
    characterCode: translate("toolbar.symbolCharacterCode"),
    codeFrom: translate("toolbar.symbolCodeFrom"),
    codeBaseName: (base) =>
      translate(`toolbar.symbolCodeBase_${base}`),
    subsetName: (id) =>
      translate(`toolbar.symbolSubset_${id}`),
    invalidCode: translate("toolbar.characterCodeDoesNotNameCharacter"),
  };
}
