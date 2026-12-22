/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// The embedded editor's sessions are MR Note's service, not part of the
// open-source editors: here the code runner's sandbox frame carries no ticket.

export const EMBED_SANDBOX_TICKET_PARAM = "embed_sandbox";

export function setEmbedSandboxTicket(_ticket: string | null | undefined): void {}

export function embedSandboxTicket(): string | null {
  return null;
}

export function withEmbedSandboxTicket(url: string): string {
  return url;
}
