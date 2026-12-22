/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Pictures a document names by a web address.
 *
 * A picture pasted from a web page arrives as `<img src="https://...">`. The
 * page's CSP admits no third-party picture host, so the editor could never
 * draw it, and a Word file or PDF cannot hold an address: the export used to
 * refuse the whole document for it. A Word user pasting the same picture gets
 * it embedded, so the editor fetches it the way Insert > Pictures > From URL
 * does -- through the server's guarded fetch (POST /uploads/web-picture: https
 * only, private hosts and redirects refused, size-capped) -- and keeps it as
 * one of the page's pictures (`mrai-picture:<sha256>`).
 *
 * - A paste fetches the pictures it brought, a few at once, each drawn as a
 *   placeholder with its loading state meanwhile (documentWebPictures.ts).
 * - A picture the document already names by an address is never changed on
 *   opening: it is drawn as a placeholder of its size with an "Embed picture"
 *   button, and embedding it is one edit the person can undo.
 * - The export fetches what is left for that file alone, or writes a
 *   placeholder linked to the address (`picture_not_embedded`).
 */

import { apiFetchRaw } from "./api";
import { uploadPagePictureBlob } from "./page-picture-upload";

/** The loss code an export names a picture it wrote as a placeholder with. */
export const PICTURE_NOT_EMBEDDED_LOSS_CODE = "picture_not_embedded";

/** A paste fetches at most this many of its pictures at once. */
export const WEB_PICTURES_AT_ONCE = 3;

/** The server's own cap (spreadsheet_web_images.MAX_WEB_IMAGE_BYTES). */
const MAX_WEB_PICTURE_BYTES = 8 * 1024 * 1024;
const WEB_PICTURE_TIMEOUT_MS = 30_000;
const STORED_PICTURE_TYPE = /^image\/(?:png|jpeg|gif|webp|bmp)$/;

/** Whether a picture's source is a web address rather than its own pixels. */
export function isWebPictureAddress(src: unknown): src is string {
  if (typeof src !== "string") return false;
  const value = src.trim().toLowerCase();
  return value.startsWith("https://") || value.startsWith("http://") || (value.startsWith("//") && value.length > 2);
}

/** The address the server's fetch is asked for (`//host/...` as https). */
function fetchableAddress(src: string): string {
  const value = src.trim();
  return value.startsWith("//") ? `https:${value}` : value;
}

/**
 * The placeholder drawn for a picture the document names by an address: the
 * box Word draws for a picture it cannot show (a white frame, a light grey
 * border, a small picture crossed out at its top left), the same one the
 * export writes. The picture is plain white at any frame; the border and the
 * crossed-out picture are the stylesheet's (`[data-web-picture]` in
 * note-editor.css), so they keep their size in a wide or flat frame. No
 * words: the button beside it says what it is.
 */
export const WEB_PICTURE_PLACEHOLDER_SRC = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(
  '<svg xmlns="http://www.w3.org/2000/svg" width="192" height="144" viewBox="0 0 192 144" preserveAspectRatio="none">' +
    '<rect width="192" height="144" fill="#fff"/></svg>',
)}`;

export class WebPictureUnavailableError extends Error {
  constructor(readonly reason: string) {
    super(`The picture could not be fetched (${reason}).`);
    this.name = "WebPictureUnavailableError";
  }
}

/** The picture at `address`, fetched by the server's guarded fetch. */
export async function fetchWebPictureBlob(address: string, signal?: AbortSignal): Promise<Blob> {
  const url = fetchableAddress(address);
  if (!url.toLowerCase().startsWith("https://")) throw new WebPictureUnavailableError("not_https");
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(), WEB_PICTURE_TIMEOUT_MS);
  const stop = () => controller.abort();
  signal?.addEventListener("abort", stop, { once: true });
  try {
    const response = await apiFetchRaw(
      "/api/v1/uploads/web-picture",
      { method: "POST", body: JSON.stringify({ url }), cache: "no-store", signal: controller.signal },
      { contentType: "application/json" },
    );
    if (!response.ok) throw new WebPictureUnavailableError(`status_${response.status}`);
    const type = (response.headers.get("content-type") ?? "").split(";", 1)[0]!.trim().toLowerCase();
    if (!STORED_PICTURE_TYPE.test(type)) throw new WebPictureUnavailableError("unsupported_type");
    const blob = await response.blob();
    if (!blob.size || blob.size > MAX_WEB_PICTURE_BYTES) throw new WebPictureUnavailableError("size");
    return blob.type ? blob : new Blob([blob], { type });
  } catch (error) {
    if (error instanceof WebPictureUnavailableError) throw error;
    throw new WebPictureUnavailableError(controller.signal.aborted ? "timeout" : "network");
  } finally {
    clearTimeout(timer);
    signal?.removeEventListener("abort", stop);
  }
}

/** Fetch the picture at `address` and keep it as one of the page's pictures:
 * its token (`mrai-picture:<sha256>`). */
export async function embedWebPicture(pageId: string, address: string, signal?: AbortSignal): Promise<string> {
  const blob = await fetchWebPictureBlob(address, signal);
  const token = await uploadPagePictureBlob(pageId, blob).catch(() => null);
  if (!token) throw new WebPictureUnavailableError("not_stored");
  return token;
}

/** What is happening to the pictures an editor names by an address, by
 * address: being fetched, or a fetch that failed. Node views draw it. */
export type WebPictureState = "pending" | "failed";

interface WebPictureStates {
  readonly states: Map<string, WebPictureState>;
  readonly listeners: Set<() => void>;
}

const statesByEditor = new WeakMap<object, WebPictureStates>();

function statesOf(owner: object): WebPictureStates {
  let found = statesByEditor.get(owner);
  if (!found) {
    found = { states: new Map(), listeners: new Set() };
    statesByEditor.set(owner, found);
  }
  return found;
}

export function webPictureState(owner: object, address: string): WebPictureState | null {
  return statesByEditor.get(owner)?.states.get(address) ?? null;
}

export function setWebPictureState(owner: object, address: string, state: WebPictureState | null): void {
  const found = statesOf(owner);
  if ((found.states.get(address) ?? null) === state) return;
  if (state) found.states.set(address, state);
  else found.states.delete(address);
  for (const listener of [...found.listeners]) listener();
}

export function onWebPictureStates(owner: object, listener: () => void): () => void {
  const found = statesOf(owner);
  found.listeners.add(listener);
  return () => found.listeners.delete(listener);
}

/** Run `tasks` at most `limit` at a time; each settles on its own. */
export function runAtMost<T>(limit: number, tasks: ReadonlyArray<() => Promise<T>>): Promise<PromiseSettledResult<T>[]> {
  const results: PromiseSettledResult<T>[] = new Array(tasks.length);
  let next = 0;
  const worker = async () => {
    while (next < tasks.length) {
      const index = next;
      next += 1;
      try {
        results[index] = { status: "fulfilled", value: await tasks[index]!() };
      } catch (reason) {
        results[index] = { status: "rejected", reason };
      }
    }
  };
  return Promise.all(Array.from({ length: Math.max(1, Math.min(limit, tasks.length)) }, worker)).then(() => results);
}

/** The event a picture's "Embed picture" button sends to its editor. */
export const EMBED_WEB_PICTURE_EVENT = "mrai:embed-web-picture";

export interface EmbedWebPictureDetail {
  readonly address: string;
  readonly pos: number | undefined;
}
