/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Refusals of a whole import selection, kept out of `page-file-import` so the
 * sidebar can recognize them without loading the importer.
 */
import { isApiRequestError } from "./api";

/**
 * Whether the import was stopped by the server's moment, not the file: the
 * API's 503 ``source_reading_interrupted`` with ``details.retryable`` (memory
 * or a wall clock run out under load, a reader process gone). The file is
 * not at fault and reads whole a moment later (corpus R492-D12): the import
 * is tried again once by itself, then the person is told the server ran out
 * of room or time and offered Retry -- never that the file is broken.
 */
export function isRetryableReadingInterruption(error: unknown): boolean {
  if (!isApiRequestError(error)) return false;
  if (error.status !== 503 || error.code !== "source_reading_interrupted") return false;
  return error.details?.retryable === true;
}

/**
 * The code, status and details of an import job's failure (`SourceImportError`
 * of lib/document-import/sourceUpload, recognized by its shape so the sidebar
 * does not load the importer): the job's own error as the API recorded it. It
 * is no ApiRequestError, so the catalogue's words for its code were never
 * looked up and every job failure read as the generic "import failed".
 */
export function importJobErrorShape(
  error: unknown,
): { code: string; status: number; details: Record<string, unknown> } | null {
  if (!(error instanceof Error) || error.name !== "SourceImportError") return null;
  const candidate = error as Error & { code?: unknown; status?: unknown; details?: unknown };
  if (typeof candidate.code !== "string" || typeof candidate.status !== "number") return null;
  const details = candidate.details && typeof candidate.details === "object" ? (candidate.details as Record<string, unknown>) : {};
  return { code: candidate.code, status: candidate.status, details };
}

/**
 * An import job the server stopped for its own moment (``details.retryable``:
 * memory or a reader run out, the storage being reconciled): the same file is
 * offered again with Retry, as a batch's reading interruption is.
 */
export function isRetryableImportJobError(error: unknown): boolean {
  return importJobErrorShape(error)?.details.retryable === true;
}

/** A refusal of a whole selection, with what decided it. */
export class PageImportSelectionError extends Error {
  readonly code: "no_files" | "too_many_files" | "batch_too_large" | "invalid_size";
  readonly details: Record<string, number | string>;

  constructor(
    code: PageImportSelectionError["code"],
    message: string,
    details: Record<string, number | string> = {},
  ) {
    super(message);
    this.name = "PageImportSelectionError";
    this.code = code;
    this.details = details;
  }
}
