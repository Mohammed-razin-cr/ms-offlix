/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { sanitizeSignatureImage } from "@mrnote/core/web/lib/pdf/signatures.ts";

export const PDF_IMAGE_OVERLAY_MIME_TYPES = new Set(["image/png", "image/jpeg"]);

/**
 * A PNG or JPEG's bytes within ``maxBytes``: the file itself when it fits,
 * else re-encoded at a smaller size (lib/office-picture-envelope), as a page
 * that can embed only so much keeps a compressed copy. Null when it cannot.
 */
export async function fittedPdfImageBytes(
  file: Blob,
  mimeType: string,
  maxBytes: number,
): Promise<Uint8Array | null> {
  if (file.size <= maxBytes) return new Uint8Array(await file.arrayBuffer());
  if (mimeType !== "image/png" && mimeType !== "image/jpeg") return null;
  const [{ fitOfficePictureBlob }, { pictureBlobFromDataUrl }] = await Promise.all([
    import("@mrnote/core/web/lib/office-picture-envelope.ts"),
    import("@mrnote/core/web/components/console/editor/native-document/documentPictureCompression.ts"),
  ]);
  const fitted = await fitOfficePictureBlob(
    file,
    mimeType,
    undefined,
    Math.floor(maxBytes / 3) * 4 + 32,
  ).catch(() => null);
  const decoded = fitted ? await pictureBlobFromDataUrl(fitted) : null;
  return decoded ? new Uint8Array(await decoded.blob.arrayBuffer()) : null;
}

/** Kinds of picture Insert Picture takes: the page embeds PNG and JPEG as
 * they are; any other the browser decodes is drawn into a PNG first. */
export const PDF_INSERT_PICTURE_ACCEPT = "image/png,image/jpeg,image/webp,image/gif,image/bmp,image/avif";

/**
 * A picture chosen for Insert Picture as the page embeds it: PNG and JPEG
 * (named by their type or, with none, by their name) as they are; a WebP,
 * GIF (its first frame), BMP or AVIF drawn into a PNG -- the picker offered
 * PNG and JPEG alone, and a picture of another kind reached the page only as
 * an image stamp. Its size in pixels, for a frame of its own proportions
 * (0 when unread). Null when the browser cannot decode it.
 */
export async function pdfInsertablePicture(file: File): Promise<Readonly<{
  blob: Blob; type: "image/png" | "image/jpeg"; width: number; height: number;
}> | null> {
  const declared = file.type.trim().toLowerCase();
  const named = /\.png$/i.test(file.name) ? "image/png" : /\.jpe?g$/i.test(file.name) ? "image/jpeg" : null;
  const type = declared === "image/png" || declared === "image/jpeg" ? declared : declared ? null : named;
  let bitmap: ImageBitmap | null = null;
  try {
    bitmap = await createImageBitmap(file);
  } catch {
    // A PNG or JPEG the browser will not measure here goes in as it is (the
    // page's writer reads its own size from it); any other kind needs drawing.
    return type ? { blob: file, type, width: 0, height: 0 } : null;
  }
  try {
    const { width, height } = bitmap;
    if (!(width > 0 && height > 0)) return null;
    if (type) return { blob: file, type, width, height };
    const canvas = document.createElement("canvas");
    canvas.width = width;
    canvas.height = height;
    const context = canvas.getContext("2d");
    if (!context) return null;
    context.drawImage(bitmap, 0, 0);
    const png = await new Promise<Blob | null>((resolve) => canvas.toBlob(resolve, "image/png"));
    canvas.width = 0;
    canvas.height = 0;
    return png ? { blob: png, type: "image/png", width, height } : null;
  } finally {
    bitmap.close();
  }
}

export function isSupportedPdfImageOverlayFile(file: File): boolean {
  const type = file.type.trim().toLowerCase();
  if (PDF_IMAGE_OVERLAY_MIME_TYPES.has(type)) return true;
  return /\.(png|jpe?g)$/i.test(file.name);
}

/** The largest picture an image stamp holds inline. */
export const PDF_RASTER_STAMP_MAX_BYTES = 1024 * 1024;

export function pdfRasterDataUrl(bytes: Uint8Array, declaredMime?: string | null) {
  if (bytes.length === 0 || bytes.length > PDF_RASTER_STAMP_MAX_BYTES) return null;
  const normalizedMime = declaredMime?.split(";", 1)[0]?.trim().toLowerCase();
  const mimeCandidates =
    normalizedMime === "image/png" || normalizedMime === "image/jpeg"
      ? [normalizedMime]
      : ["image/png", "image/jpeg"];
  let binary = "";
  for (let offset = 0; offset < bytes.length; offset += 0x8000) {
    binary += String.fromCharCode(...bytes.subarray(offset, offset + 0x8000));
  }
  const payload = globalThis.btoa(binary);
  for (const mime of mimeCandidates) {
    const image = sanitizeSignatureImage(`data:${mime};base64,${payload}`);
    if (image) return image;
  }
  return null;
}
