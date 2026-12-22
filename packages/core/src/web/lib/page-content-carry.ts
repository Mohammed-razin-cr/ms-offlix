/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
const CARRIED_KEY = /^mr[A-Z]/;
/** A carried member past this size (as JSON text) is not carried (a stored content is the server's, but bounded). */
export const MAX_CARRIED_CONTENT_MEMBER_LENGTH = 4_000_000;

export function isCarriedContentKey(key: string): boolean {
  return CARRIED_KEY.test(key);
}

function bounded(value: unknown): boolean {
  try {
    const text = JSON.stringify(value);
    return typeof text === "string" && text.length <= MAX_CARRIED_CONTENT_MEMBER_LENGTH;
  } catch {
    return false;
  }
}

/** The members of a stored content this module carries (null: none). */
export function carriedContentMembers(stored: unknown): Readonly<Record<string, unknown>> | null {
  if (!stored || typeof stored !== "object" || Array.isArray(stored)) return null;
  let out: Record<string, unknown> | null = null;
  for (const [key, value] of Object.entries(stored as Record<string, unknown>)) {
    if (!isCarriedContentKey(key) || value === undefined || !bounded(value)) continue;
    (out ??= {})[key] = value;
  }
  return out;
}

/** `next` with the carried members it does not hold itself (the same object when there are none to add). */
export function withCarriedContentMembers<T extends Record<string, unknown>>(
  next: T,
  carried: Readonly<Record<string, unknown>> | null,
): T {
  if (!carried) return next;
  let out: Record<string, unknown> | null = null;
  for (const [key, value] of Object.entries(carried)) {
    if (Object.hasOwn(next, key)) continue;
    (out ??= { ...next })[key] = value;
  }
  return (out ?? next) as T;
}
