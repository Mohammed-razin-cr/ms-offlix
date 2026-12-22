/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import type { DocumentIssue } from "./DocumentIssueNotice";
import { isApiRequestError } from "../../lib/api";
import { DECK_PART_ROOM_NOT_SAVED_EVENT } from "../../lib/notebook-events";
import {
  discardPageRoomChanges,
  PAGE_ROOM_PART_KEY,
  restorePageRoomChanges,
  savePartRoomNow,
  type DeckPartRoomUnsaved,
} from "../../lib/notebook-sdk";

type Translate = (key: string, values?: Record<string, string | number>) => string;

export interface PartRoomIssueHost {
  pageId: string;
  t: Translate;
  /** The notice of a later part's room, in the editor's words (the deck names its slides). */
  partLabel: (room: DeckPartRoomUnsaved) => string;
  /** Say something the member must read (a toast, or an alert where the editor has none). */
  tell: (message: string) => void;
  /** Ask before discarding; true to go on. */
  confirm: (message: string) => boolean;
  /** When the member may not write: the actions are shown disabled. */
  readOnly?: boolean;
  /** The time a set-aside room's changes were kept, as Versions shows it. */
  formatTime?: (at: string) => string;
  /** Open the page's version history, where a set-aside room's changes are kept (the editor's own pane). */
  openVersions?: () => void;
}

/** The refusal code of a page room's edit made on a deck's first slides as handed out, set aside when the
 * deck's whole read had rewritten them (server `deck_first_part_rewrite.HOLD_CODE`). */
export const FIRST_SLIDES_REWRITTEN_CODE = "deck_first_part_rewritten";

/** The page's own room's edit on a deck's first slides the import rewrote, kept as a version: the room's note
 * of it, or null. While it stands the window's save state is not a plain "Saved" (the edit is not in the
 * page). `key` changes when a further edit joins the same version. */
export function firstSlidesChangeSetAside(
  rooms: readonly DeckPartRoomUnsaved[],
): { holdId: string; key: string } | null {
  for (const room of rooms) {
    if (room.part_key === PAGE_ROOM_PART_KEY && room.hold_id && room.code === FIRST_SLIDES_REWRITTEN_CODE) {
      return { holdId: room.hold_id, key: `${room.hold_id}:${room.at ?? ""}` };
    }
  }
  return null;
}

/** The page is read again by usePartRoomsUnsaved: what the server says now is shown. */
function readAgain(pageId: string): void {
  if (typeof window === "undefined") return;
  window.dispatchEvent(new CustomEvent(DECK_PART_ROOM_NOT_SAVED_EVENT, { detail: { room: pageId } }));
}

export function partRoomIssues(rooms: readonly DeckPartRoomUnsaved[], host: PartRoomIssueHost): DocumentIssue[] {
  const { pageId, t } = host;
  return rooms.map((room): DocumentIssue => {
    if (room.part_key === PAGE_ROOM_PART_KEY && room.hold_id) {
      const holdId = room.hold_id;
      const time = room.at ? (host.formatTime?.(room.at) ?? room.at) : "";
      const discard = {
        label: t("importStatus.roomChangesDiscard"),
        testId: "page-room-changes-discard",
        disabled: host.readOnly,
        onClick: () => {
          if (!host.confirm(t("importStatus.roomChangesDiscardConfirm"))) return;
          void discardPageRoomChanges(pageId, holdId).then(
            () => readAgain(pageId),
            (error: unknown) => host.tell(t("importStatus.roomChangesRestoreFailed", {
              reason: error instanceof Error ? error.message : String(error),
            })),
          );
        },
      };
      const restore = {
        label: t("importStatus.roomChangesRestore"),
        disabled: host.readOnly,
        onClick: () => {
          void restorePageRoomChanges(pageId, holdId).then(
            () => readAgain(pageId),
            (error: unknown) => {
              host.tell(isApiRequestError(error) && error.code === "page_room_changes_page_moved"
                ? t("importStatus.roomChangesMoved", { time })
                : t("importStatus.roomChangesRestoreFailed", {
                  reason: error instanceof Error ? error.message : String(error),
                }));
              readAgain(pageId);
            },
          );
        },
      };
      if (room.code === FIRST_SLIDES_REWRITTEN_CODE) {
        const view = host.openVersions;
        return {
          key: `page-room-changes-${holdId}`,
          tone: "warning",
          label: t("importStatus.firstSlidesChangeSetAside"),
          description: t("importStatus.firstSlidesChangeFind"),
          testId: "page-room-first-slides-change-set-aside",
          ...(view
            ? { action: { label: t("pages.heldRecoverableCopyView"), onClick: view }, secondaryAction: discard }
            : { action: { label: discard.label, disabled: discard.disabled, onClick: discard.onClick } }),
        };
      }
      return {
        key: `page-room-changes-${holdId}`,
        tone: "error",
        label: t("importStatus.roomChangesSetAside"),
        description: room.restorable ? t("importStatus.roomChangesRestorable") : t("importStatus.roomChangesNotRestorable"),
        testId: "page-room-changes-set-aside",
        ...(room.restorable
          ? { action: restore, secondaryAction: discard }
          : { action: { label: discard.label, disabled: discard.disabled, onClick: discard.onClick } }),
      };
    }
    return {
      key: `part-room-unsaved-${room.part_key}`,
      tone: "error",
      label: host.partLabel(room),
      description: room.message || undefined,
      testId: "part-room-unsaved",
      action: {
        label: t("importStatus.partRoomRetry"),
        disabled: host.readOnly,
        onClick: () => {
          void savePartRoomNow(pageId, room.part_key).then(() => readAgain(pageId), () => readAgain(pageId));
        },
      },
    };
  });
}
