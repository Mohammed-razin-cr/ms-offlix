/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { getApiBaseUrl } from "./env";
import { isLoopbackHost } from "./network-hosts";

export const API_REACHABLE_AGAIN_EVENT = "mrai:api-reachable-again";














export function browserOfflineForApi(): boolean {
  if (typeof navigator === "undefined" || navigator.onLine !== false) return false;
  let host = "";
  try { host = new URL(getApiBaseUrl()).hostname; } catch { host = typeof location !== "undefined" ? location.hostname : ""; }
  return !isLoopbackHost(host);
}

let unreachableSince: number | null = null;

/** A request to the API got no answer (not one the caller cancelled). */
export function noteApiUnreachable(now: number = Date.now()): void {
  unreachableSince ??= now;
}

/** A request to the API was answered. A gateway's 502-504 is the API not
 * being there, not an answer from it. */
export function noteApiAnswered(status: number): void {
  if (status >= 502 && status <= 504) return;
  if (unreachableSince === null) return;
  unreachableSince = null;
  if (typeof window !== "undefined") window.dispatchEvent(new CustomEvent(API_REACHABLE_AGAIN_EVENT));
}

/** Since when the API has not answered (ms), or null when it answers. */
export function apiUnreachableSince(): number | null {
  return unreachableSince;
}

/** Tests only. */
export function resetApiReachabilityForTests(): void {
  unreachableSince = null;
}
