/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The pictures an imported Word document names by digest.
 *
 * The server's twin is `apps/api/app/services/file_adapters/docx/picture_references.py`.
 * A document imported from Word names each of its pictures by the digest of
 * its bytes, `mrai-picture:<sha256>`, and the bytes stay in the stored file,
 * read from `GET /api/v1/pages/{page}/pictures/{sha256}` -- the file's own
 * picture at its own fidelity, never a downscaled copy.
 *
 * The token is what the document holds: every save, the collaboration
 * document, history and Undo carry it as an ordinary string. Only the picture
 * the editor draws turns it into that URL (`ImageResizeNodeView`). Which page
 * holds a picture is learned when a document page is read
 * (`registerDocumentPictureReferences`); a token no page read so far names is
 * drawn from the document opened last.
 */

import { apiGet } from "./api";
import { assertPageKey } from "./page-key-guard";
import { pagePictureUrl, pictureObjectTokenSha } from "./page-picture-objects";
import { activeMountWorkspaceId, mountWorkspaceFor } from "./workspace-mounts";

interface PictureHome {
  readonly pageId: string;
  readonly workspaceId: string | null;
}

/** Bounded like the server's per-page bound; the oldest entries go first. */
const REGISTRY_LIMIT = 20_000;
const homes = new Map<string, PictureHome>();
let lastHome: PictureHome | null = null;
/** Drawers of a token no page read so far named, told when a page is read. */
const waiting = new Set<() => void>();

/**
 * Pictures this tab holds a stand-in for until they are stored beside the page
 * (lib/document-picture-objects-upload): a `data:` picture longer than a
 * saved page may hold is named by a small placeholder of its own, and this tab
 * draws the picture itself in its place. Keyed by the placeholder's `src`.
 */
const pendingPictures = new Map<string, string>();
const PENDING_PICTURES_LIMIT = 64;

function visit(node: unknown, found: Set<string>, depth: number): void {
  if (depth > 200 || !node || typeof node !== "object") return;
  if (Array.isArray(node)) {
    for (const child of node) visit(child, found, depth + 1);
    return;
  }
  // Any record naming a picture by token: a picture node's attrs, and the
  // pictures a header/footer band holds in the document's own attrs
  // (`headerRich[].images[]`, `sectionBands[]`), which are no node's attrs.
  const record = node as Record<string, unknown>;
  const sha = pictureObjectTokenSha(record.src);
  if (sha) found.add(sha);
  for (const child of Object.values(record)) {
    if (child && typeof child === "object") visit(child, found, depth + 1);
  }
}

export function documentPictureReferenceShas(content: unknown): Set<string> {
  const found = new Set<string>();
  visit(content, found, 0);
  return found;
}

/**
 * Remember that `pageId` holds every picture its stored `content` names, so
 * the editor can draw them. Call it with a document page as the API answered it.
 */
export function registerDocumentPictureReferences(
  pageId: string,
  content: unknown,
  notebookId?: string | null,
): void {
  assertPageKey(pageId, "document-picture-references registerDocumentPictureReferences");
  if (!pageId) return;
  watchPicturesStillDrawn();
  const workspaceId =
    (notebookId ? mountWorkspaceFor(notebookId) : null) ?? activeMountWorkspaceId();
  const home: PictureHome = { pageId, workspaceId };
  lastHome = home;
  for (const sha of documentPictureReferenceShas(content)) {
    homes.delete(sha);
    if (homes.size >= REGISTRY_LIMIT) {
      const oldest = homes.keys().next().value;
      if (oldest !== undefined) homes.delete(oldest);
    }
    homes.set(sha, home);
  }
  for (const listener of [...waiting]) listener();
}

/**
 * Call `listener` after each page read from now on, until the returned
 * function is called: a picture drawn before its page was read (the editor
 * can draw a document's room before the page itself is read) resolves its
 * token again then, rather than staying blank (corpus R281-D10: seven cell
 * pictures, drawn once and never again).
 */
export function onDocumentPictureReferencesRegistered(listener: () => void): () => void {
  waiting.add(listener);
  return () => {
    waiting.delete(listener);
  };
}

/**
 * Whether `src` is drawn from the page that holds it: anything but a token,
 * or a token a page read so far names. A token no page named yet is drawn
 * from the document opened last ({@link documentPictureDisplaySrc}), or not
 * at all: that is a guess until its page is read.
 */
export function documentPictureHomeKnown(src: unknown): boolean {
  const sha = pictureObjectTokenSha(typeof src === "string" ? src : "");
  return !sha || homes.has(sha);
}

/**
 * Draw `img` from `src` ({@link documentPictureDisplaySrc}); a token no page
 * read so far names is drawn again from its own page once that page is read.
 * Returns a function that stops waiting (call it when the picture is redrawn
 * or goes away).
 */
export function drawDocumentPicture(img: HTMLImageElement, src: unknown): () => void {
  img.src = documentPictureDisplaySrc(src);
  if (documentPictureHomeKnown(src)) return () => {};
  const stop = onDocumentPictureReferencesRegistered(() => {
    if (!documentPictureHomeKnown(src)) return;
    stop();
    const later = documentPictureDisplaySrc(src);
    if (img.getAttribute("src") !== later) img.src = later;
  });
  return stop;
}

/**
 * The address a picture is drawn from: the stored picture's URL for a token,
 * `src` itself for anything else (a `data:` picture, a link). A token no
 * document read so far holds is drawn from the document opened last.
 */
export function documentPictureDisplaySrc(src: unknown): string {
  const value = typeof src === "string" ? src : "";
  const pending = pendingPictures.get(value);
  if (pending !== undefined) return pending;
  const sha = pictureObjectTokenSha(value);
  if (!sha) return value;
  const home = homes.get(sha) ?? lastHome;
  return home ? pagePictureUrl(home.pageId, sha, home.workspaceId) : "";
}

/** Draw `original` wherever the page names `placeholder`, in this tab. */
export function notePendingDocumentPicture(placeholder: string, original: string): void {
  pendingPictures.delete(placeholder);
  if (pendingPictures.size >= PENDING_PICTURES_LIMIT) {
    const oldest = pendingPictures.keys().next().value;
    if (oldest !== undefined) pendingPictures.delete(oldest);
  }
  pendingPictures.set(placeholder, original);
}

/** The picture a placeholder stands for in this tab, or null. */
export function pendingDocumentPictureData(src: unknown): string | null {
  return typeof src === "string" ? pendingPictures.get(src) ?? null : null;
}

/** Test seam: forget every registered page. */
// ── pictures the server is still drawing ───────────────────────────────────
//
// A Word metafile drawn after its import (the API's `page_metafile_rasters`,
// `docxLadder`) is answered, while its render has not landed, as one light grey
// pixel (and, if LibreOffice cannot draw it, one transparent pixel): drawn at
// the picture's own size, a grey box where the picture goes. Whatever drew the
// `<img>` (a node view, a band, a thumbnail), its load is seen here: a picture
// of the page-picture route that came back 1x1 is asked about
// (`GET /pages/:id/pictures-state`) until its render lands, and then read again;
// one that cannot be drawn is outlined and says so. A room's
// `pagePictureReady` does not reach a document edited in part rooms, so this
// asks. Nothing is asked of a picture that loaded at its own size.

const PICTURE_ROUTE_RE = /\/api\/v1\/pages\/([^/?#]+)\/pictures\/([0-9a-f]{64})(?:\?([^#]*))?/;
/** How long after a stand-in, and then between, the page is asked again. */
const STILL_DRAWN_POLL_MS = [2_000, 3_000, 5_000, 8_000, 10_000] as const;
/** Asked about for this long at most (a page whose renders stopped). */
const STILL_DRAWN_GIVE_UP_MS = 15 * 60_000;
/** The most pictures one read asks about (the API's own limit). */
const STILL_DRAWN_PER_READ = 64;
const SETTLED_LIMIT = 20_000;
export const PICTURE_NOT_DRAWN_ATTR = "data-mrai-picture-not-drawn";
const PICTURE_NOT_DRAWN_TITLE = "此图片无法绘制（原文件中的图片保持不变）";

interface StillDrawnPage {
  /** The route's own query (workspace, embed ticket) without `ready`. */
  query: string;
  readonly shas: Map<string, Set<HTMLImageElement>>;
  timer: ReturnType<typeof setTimeout> | null;
  round: number;
  since: number;
  reading: boolean;
}

const stillDrawn = new Map<string, StillDrawnPage>();
/** `pageId:sha` of pictures answered not drawn. */
const notDrawnPictures = new Set<string>();
/** `pageId:sha` of pictures read again once drawn: a 1x1 picture of its own is not asked about twice. */
const settledPictures = new Set<string>();
let readyReads = 0;
let watching = false;

function remember(set: Set<string>, key: string): void {
  set.delete(key);
  if (set.size >= SETTLED_LIMIT) {
    const oldest = set.values().next().value;
    if (oldest !== undefined) set.delete(oldest);
  }
  set.add(key);
}

function routeOf(img: HTMLImageElement): { pageId: string; sha: string; query: string } | null {
  const match = PICTURE_ROUTE_RE.exec(img.getAttribute("src") || img.currentSrc || "");
  if (!match) return null;
  const query = (match[3] ?? "")
    .split("&")
    .filter((pair) => pair && !/^(ready|retry|nowait|thumb)=/.test(pair))
    .join("&");
  return { pageId: decodeURIComponent(match[1]), sha: match[2], query };
}

function markNotDrawn(img: HTMLImageElement): void {
  if (img.getAttribute(PICTURE_NOT_DRAWN_ATTR) === "true") return;
  img.setAttribute(PICTURE_NOT_DRAWN_ATTR, "true");
  img.title = PICTURE_NOT_DRAWN_TITLE;
  img.style.outline = "1px dashed #a6a6a6";
  img.style.outlineOffset = "-1px";
}

function unmarkNotDrawn(img: HTMLImageElement): void {
  if (img.getAttribute(PICTURE_NOT_DRAWN_ATTR) !== "true") return;
  img.removeAttribute(PICTURE_NOT_DRAWN_ATTR);
  if (img.title === PICTURE_NOT_DRAWN_TITLE) img.removeAttribute("title");
  img.style.outline = "";
  img.style.outlineOffset = "";
}

function readAgain(img: HTMLImageElement, pageId: string, sha: string): void {
  const route = routeOf(img);
  if (!img.isConnected || !route || route.pageId !== pageId || route.sha !== sha) return;
  const base = `/api/v1/pages/${encodeURIComponent(pageId)}/pictures/${sha}`;
  readyReads += 1;
  img.src = `${base}?${route.query ? `${route.query}&` : ""}ready=${readyReads}`;
}

function scheduleStillDrawn(pageId: string, page: StillDrawnPage): void {
  if (page.timer !== null || page.reading) return;
  const delay = STILL_DRAWN_POLL_MS[Math.min(page.round, STILL_DRAWN_POLL_MS.length - 1)];
  page.timer = setTimeout(() => {
    page.timer = null;
    void readStillDrawn(pageId, page);
  }, delay);
}

async function readStillDrawn(pageId: string, page: StillDrawnPage): Promise<void> {
  for (const [sha, imgs] of page.shas) {
    for (const img of imgs) if (!img.isConnected) imgs.delete(img);
    if (imgs.size === 0) page.shas.delete(sha);
  }
  if (page.shas.size === 0 || Date.now() - page.since > STILL_DRAWN_GIVE_UP_MS) {
    stillDrawn.delete(pageId);
    return;
  }
  const asked = [...page.shas.keys()].slice(0, STILL_DRAWN_PER_READ);
  const query = [page.query, ...asked.map((sha) => `sha=${sha}`)].filter(Boolean).join("&");
  page.reading = true;
  let answer: { pending?: unknown; notDrawn?: unknown } | null = null;
  try {
    answer = await apiGet<{ pending?: unknown; notDrawn?: unknown }>(
      `/api/v1/pages/${encodeURIComponent(pageId)}/pictures-state?${query}`,
      { cache: "no-store" },
    );
  } catch {
    answer = null;
  } finally {
    page.reading = false;
  }
  page.round += 1;
  if (answer && Array.isArray(answer.pending)) {
    const pending = new Set(answer.pending.filter((sha): sha is string => typeof sha === "string"));
    const notDrawn = new Set(
      (Array.isArray(answer.notDrawn) ? answer.notDrawn : []).filter((sha): sha is string => typeof sha === "string"),
    );
    for (const sha of asked) {
      if (pending.has(sha)) continue;
      const imgs = page.shas.get(sha);
      page.shas.delete(sha);
      if (!imgs) continue;
      const key = `${pageId}:${sha}`;
      if (notDrawn.has(sha)) {
        remember(notDrawnPictures, key);
        for (const img of imgs) markNotDrawn(img);
      } else {
        remember(settledPictures, key);
        for (const img of imgs) readAgain(img, pageId, sha);
      }
    }
  }
  if (page.shas.size === 0) {
    if (stillDrawn.get(pageId) === page) stillDrawn.delete(pageId);
    return;
  }
  scheduleStillDrawn(pageId, page);
}

function onPictureLoaded(event: Event): void {
  const img = event.target;
  if (typeof HTMLImageElement === "undefined" || !(img instanceof HTMLImageElement)) return;
  const route = routeOf(img);
  // A Word page's picture only (a deck says what it did not draw itself).
  if (!route || !homes.has(route.sha)) return;
  const key = `${route.pageId}:${route.sha}`;
  if (img.naturalWidth !== 1 || img.naturalHeight !== 1) {
    unmarkNotDrawn(img);
    return;
  }
  if (notDrawnPictures.has(key)) {
    markNotDrawn(img);
    return;
  }
  if (settledPictures.has(key)) return;
  let page = stillDrawn.get(route.pageId);
  if (!page) {
    page = { query: route.query, shas: new Map(), timer: null, round: 0, since: Date.now(), reading: false };
    stillDrawn.set(route.pageId, page);
  }
  const imgs = page.shas.get(route.sha) ?? new Set<HTMLImageElement>();
  imgs.add(img);
  page.shas.set(route.sha, imgs);
  scheduleStillDrawn(route.pageId, page);
}

/** The page-picture route's stand-ins are watched (once; a Word page registering its pictures starts it). */
export function watchPicturesStillDrawn(): void {
  if (watching || typeof document === "undefined") return;
  watching = true;
  // `load` does not bubble: seen on its way down.
  document.addEventListener("load", onPictureLoaded, true);
}

/** A print's wait for the page's renders gives up when none lands for this long. */
const PRINT_DRAWN_STALL_MS = 120_000;
const PRINT_DRAWN_POLL_MS = 2_000;

function abortableDelay(ms: number, signal?: AbortSignal): Promise<void> {
  return new Promise((resolve) => {
    if (signal?.aborted) return resolve();
    const done = () => {
      clearTimeout(timer);
      signal?.removeEventListener("abort", done);
      resolve();
    };
    const timer = setTimeout(done, ms);
    signal?.addEventListener("abort", done, { once: true });
  });
}

/**
 * Before a print of `root` (a print window's copy of a Word page): every
 * picture the server is still drawing for the pages its pictures come from
 * (`GET /pages/:id/pictures-state?whole=1`), waited for, `onProgress` told how
 * many are left; then each picture of `root` answered as a stand-in is read
 * again. "stalled": none landed for two minutes (the print then refuses,
 * visibly, rather than print grey boxes). Nothing is asked of a page whose
 * pictures all loaded at their own size.
 */
/** Whether `root` holds a picture of a Word page (the print asks after those only). */
export function holdsDocumentPictures(root: ParentNode): boolean {
  for (const img of Array.from(root.querySelectorAll("img")) as HTMLImageElement[]) {
    const route = routeOf(img);
    if (route && homes.has(route.sha)) return true;
  }
  return false;
}

export async function documentPicturesDrawnForPrint(
  root: ParentNode,
  options: { signal?: AbortSignal; onProgress?: (left: number) => void } = {},
): Promise<"drawn" | "stalled" | "aborted"> {
  const imgs = Array.from(root.querySelectorAll("img")) as HTMLImageElement[];
  const pages = new Map<string, string>();
  for (const img of imgs) {
    const route = routeOf(img);
    if (route && homes.has(route.sha) && !pages.has(route.pageId)) pages.set(route.pageId, route.query);
  }
  for (const [pageId, query] of pages) {
    let first = true;
    let left = Number.POSITIVE_INFINITY;
    let since = Date.now();
    for (;;) {
      if (options.signal?.aborted) return "aborted";
      let answer: { pendingCount?: unknown } | null = null;
      try {
        answer = await apiGet<{ pendingCount?: unknown }>(
          `/api/v1/pages/${encodeURIComponent(pageId)}/pictures-state?${[query, "whole=1", first ? "begin=1" : ""].filter(Boolean).join("&")}`,
          { cache: "no-store" },
        );
      } catch {
        answer = null;
      }
      first = false;
      const count = typeof answer?.pendingCount === "number" ? answer.pendingCount : null;
      if (count === 0) break;
      if (count !== null) {
        if (count < left) since = Date.now();
        left = count;
        options.onProgress?.(count);
      }
      if (Date.now() - since > PRINT_DRAWN_STALL_MS) return "stalled";
      await abortableDelay(PRINT_DRAWN_POLL_MS, options.signal);
    }
  }
  if (options.signal?.aborted) return "aborted";
  for (const img of imgs) {
    const route = routeOf(img);
    if (!route || !homes.has(route.sha)) continue;
    if (img.complete && img.naturalWidth === 1 && img.naturalHeight === 1) {
      remember(settledPictures, `${route.pageId}:${route.sha}`);
      readAgain(img, route.pageId, route.sha);
    }
  }
  return "drawn";
}

export function resetDocumentPictureReferencesForTests(): void {
  for (const page of stillDrawn.values()) if (page.timer !== null) clearTimeout(page.timer);
  stillDrawn.clear();
  notDrawnPictures.clear();
  settledPictures.clear();
  readyReads = 0;
  if (watching && typeof document !== "undefined") document.removeEventListener("load", onPictureLoaded, true);
  watching = false;
  pendingPictures.clear();
  homes.clear();
  lastHome = null;
  waiting.clear();
}
