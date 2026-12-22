/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The notice an exported Word file or PDF gets when some of its pictures are
 * placeholders (`picture_not_embedded`): pictures the page names by a web
 * address the export could not fetch (lib/document-web-pictures). "Show"
 * selects the first such picture, where its own "Embed picture" button is.
 */

import type { Editor } from "@tiptap/core";

import { ToastAction } from "@mrnote/core/web/components/ui/toast.tsx";
import { toast } from "@mrnote/core/web/hooks/use-toast.ts";
import { PICTURE_NOT_EMBEDDED_LOSS_CODE, isWebPictureAddress } from "@mrnote/core/web/lib/document-web-pictures.ts";

type Translate = (key: string) => string;

/** Where the first picture the document names by a web address is. */
export function firstWebPicturePosition(editor: Editor | null | undefined): number | null {
  if (!editor || editor.isDestroyed) return null;
  let found: number | null = null;
  editor.state.doc.descendants((node, pos) => {
    if (found !== null) return false;
    const attrs = node.attrs as { src?: unknown; attachment_id?: unknown };
    if (
      (node.type.name === "image" || node.type.name === "inlineImage") &&
      !(typeof attrs.attachment_id === "string" && attrs.attachment_id.trim()) &&
      isWebPictureAddress(attrs.src)
    ) {
      found = pos;
      return false;
    }
    return true;
  });
  return found;
}











export function showFirstWebPicture(editor: Editor | null | undefined): boolean {
  const pos = firstWebPicturePosition(editor);
  if (!editor || editor.isDestroyed || pos === null) return false;
  editor.view.focus();
  return editor.chain().setNodeSelection(pos).scrollIntoView().run();
}

/** Say so when a downloaded export holds picture placeholders. */
export function noticeWebPicturesNotEmbedded(
  lossCodes: readonly string[],
  editor: Editor | null | undefined,
  t: Translate,
): boolean {
  if (!lossCodes.includes(PICTURE_NOT_EMBEDDED_LOSS_CODE)) return false;
  const showable = firstWebPicturePosition(editor) !== null;
  toast({
    title: t("toolbar.exportPicturesNotEmbedded"),
    description: t("toolbar.exportPicturesNotEmbeddedHint"),
    ...(showable
      ? {
          action: (
            <ToastAction
              altText={t("toolbar.exportPicturesNotEmbeddedShow")}
              data-testid="export-pictures-not-embedded-show"
              onClick={() => showFirstWebPicture(editor)}
            >
              {t("toolbar.exportPicturesNotEmbeddedShow")}
            </ToastAction>
          ),
        }
      : {}),
  });
  return true;
}
