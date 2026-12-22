/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Pictures a document names by a web address (lib/document-web-pictures).
 *
 * - A paste (or drop) that brings such pictures fetches them at once, at most
 *   WEB_PICTURES_AT_ONCE at a time, each drawn as its placeholder with the
 *   loading state meanwhile. A picture fetched is kept as one of the page's
 *   pictures and the paste names it by its token: housekeeping of the paste,
 *   not an edit of its own, so one Undo still takes the paste back. One that
 *   cannot be fetched keeps its frame and its "Embed picture" button, and the
 *   paste says how many (`onPasteUnavailable`).
 * - A picture the page already named by an address when it opened is never
 *   changed by opening it: its button fetches it, and that is one edit the
 *   person can undo.
 */

import { Extension } from "@tiptap/core";
import type { Editor } from "@tiptap/core";
import type { Node as ProseMirrorNode } from "@tiptap/pm/model";
import { Plugin, PluginKey, type Transaction } from "@tiptap/pm/state";
import type { EditorView } from "@tiptap/pm/view";
import { ySyncPluginKey } from "@tiptap/y-tiptap";

import { SAVED_WITHOUT_HISTORY_META } from "@mrnote/core/web/components/console/editor/native-document/readOnlyTransactionAuthority.ts";

import {
  EMBED_WEB_PICTURE_EVENT,
  WEB_PICTURES_AT_ONCE,
  embedWebPicture,
  isWebPictureAddress,
  runAtMost,
  setWebPictureState,
  webPictureState,
  type EmbedWebPictureDetail,
} from "@mrnote/core/web/lib/document-web-pictures.ts";

const PICTURE_NODE_TYPES = new Set(["image", "inlineImage"]);

export interface DocumentWebPicturesOptions {
  readonly getPageId: () => string | null | undefined;
  /** `count` pictures a paste brought could not be fetched. */
  readonly onPasteUnavailable?: (count: number) => void;
  /** The picture whose button was pressed could not be fetched. */
  readonly onEmbedUnavailable?: () => void;
  /** Fetch one picture into the page: its token (tests stand in for it). */
  readonly embed?: (pageId: string, address: string) => Promise<string>;
}

function webAddressOf(node: ProseMirrorNode): string | null {
  if (!PICTURE_NODE_TYPES.has(node.type.name)) return null;
  const attrs = node.attrs as { src?: unknown; attachment_id?: unknown };
  if (typeof attrs.attachment_id === "string" && attrs.attachment_id.trim()) return null;
  return isWebPictureAddress(attrs.src) ? attrs.src : null;
}

/** The web addresses the document's pictures name. */
export function documentWebPictureAddresses(doc: ProseMirrorNode): Set<string> {
  const found = new Set<string>();
  doc.descendants((node) => {
    const address = webAddressOf(node);
    if (address) found.add(address);
    return true;
  });
  return found;
}

/** Name every picture of `view` that names `address` by `token` instead. */
function swapAddress(view: EditorView, address: string, token: string, asEdit: boolean): boolean {
  const tr = view.state.tr;
  view.state.doc.descendants((node, pos) => {
    if (webAddressOf(node) === address) {
      tr.setNodeMarkup(pos, undefined, { ...node.attrs, src: token });
    }
    return true;
  });
  if (!tr.docChanged) return false;
  // A paste's pictures are the paste's: Undo takes the paste back whole.
  view.dispatch(asEdit ? tr : asPasteHousekeeping(tr));
  return true;
}

function fromPasteOrDrop(transactions: readonly Transaction[]): boolean {
  return transactions.some((tr) => {
    const event = tr.getMeta("uiEvent");
    return tr.docChanged && (event === "paste" || event === "drop");
  });
}

/** Whether the change is an Undo or Redo: prosemirror-history's own meta,
 * a Yjs room's undo (y-prosemirror), or the paged canonical bridge applying
 * its history (`isCanonicalDocumentHistoryTransaction`). */
function fromHistory(editor: Editor, transactions: readonly Transaction[]): boolean {
  const bridge = (editor.storage as { collaboration?: { pagedBridge?: { isApplyingHistory?: () => boolean } | null } })
    .collaboration?.pagedBridge;
  if (bridge?.isApplyingHistory?.() === true) return true;
  return transactions.some((tr) => {
    if (!tr.docChanged) return false;
    if (tr.getMeta("history$") !== undefined) return true;
    const sync = tr.getMeta(ySyncPluginKey) as { isUndoRedoOperation?: unknown } | undefined;
    return sync?.isUndoRedoOperation === true;
  });
}






function asPasteHousekeeping(tr: Transaction): Transaction {
  return tr.setMeta("addToHistory", false).setMeta(SAVED_WITHOUT_HISTORY_META, true);
}

export function createDocumentWebPicturesExtension(options: DocumentWebPicturesOptions) {
  return Extension.create({
    name: "documentWebPictures",
    addProseMirrorPlugins() {
      const editor = this.editor as Editor;
      let liveView: EditorView | null = null;
      let destroyed = false;
      // What a paste's pictures were fetched as, by address: Redo replays the
      // paste as it was typed (its swap is not a step of its own, so that one
      // Undo takes the whole paste back), and names the address again; it is
      // named by its token again at once.
      const pastedTokens = new Map<string, string>();

      const fetchInto = async (address: string): Promise<string> => {
        const pageId = options.getPageId();
        if (!pageId) throw new Error("no page");
        setWebPictureState(editor, address, "pending");
        try {
          const token = await (options.embed ?? embedWebPicture)(pageId, address);
          setWebPictureState(editor, address, null);
          return token;
        } catch (error) {
          setWebPictureState(editor, address, "failed");
          throw error;
        }
      };

      const embedPasted = (addresses: readonly string[]) => {
        const fresh = addresses.filter((address) => webPictureState(editor, address) !== "pending");
        if (!fresh.length) return;
        for (const address of fresh) setWebPictureState(editor, address, "pending");
        void runAtMost(
          WEB_PICTURES_AT_ONCE,
          fresh.map((address) => async () => {
            const token = await fetchInto(address);
            pastedTokens.set(address, token);
            if (!destroyed && liveView) swapAddress(liveView, address, token, false);
          }),
        ).then((results) => {
          const failed = results.filter((result) => result.status === "rejected").length;
          if (failed && !destroyed) options.onPasteUnavailable?.(failed);
        });
      };

      return [
        new Plugin({
          key: new PluginKey("documentWebPictures"),
          appendTransaction(transactions, oldState, newState) {
            if (!editor.isEditable) return null;
            if (pastedTokens.size && fromHistory(editor, transactions)) {
              // A paste redone: its pictures as they were fetched.
              const tr = newState.tr;
              newState.doc.descendants((node, pos) => {
                const address = webAddressOf(node);
                const token = address ? pastedTokens.get(address) : undefined;
                if (token) tr.setNodeMarkup(pos, undefined, { ...node.attrs, src: token });
                return true;
              });
              return tr.docChanged ? asPasteHousekeeping(tr) : null;
            }
            if (!fromPasteOrDrop(transactions)) return null;
            const before = documentWebPictureAddresses(oldState.doc);
            const brought = [...documentWebPictureAddresses(newState.doc)].filter((address) => !before.has(address));
            // After this transaction is applied: the swap reads the new state.
            if (brought.length) queueMicrotask(() => embedPasted(brought));
            return null;
          },
          view(view) {
            liveView = view;
            const onEmbed = (event: Event) => {
              const detail = (event as CustomEvent<EmbedWebPictureDetail>).detail;
              if (!detail?.address || !editor.isEditable) return;
              if (webPictureState(editor, detail.address) === "pending") return;
              void fetchInto(detail.address)
                .then((token) => {
                  if (destroyed || !liveView) return;
                  // One edit: every picture of the page that names the
                  // address. Undo names the address again (and keeps it:
                  // it is no paste's picture any more).
                  pastedTokens.delete(detail.address);
                  swapAddress(liveView, detail.address, token, true);
                })
                .catch(() => {
                  if (!destroyed) options.onEmbedUnavailable?.();
                });
            };
            view.dom.addEventListener(EMBED_WEB_PICTURE_EVENT, onEmbed);
            return {
              update(next) {
                liveView = next;
              },
              destroy() {
                destroyed = true;
                liveView = null;
                view.dom.removeEventListener(EMBED_WEB_PICTURE_EVENT, onEmbed);
              },
            };
          },
        }),
      ];
    },
  });
}
