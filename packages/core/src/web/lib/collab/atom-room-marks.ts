/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The marks an inline atom carries through the shared document (R545-D02).
 *
 * The room is Yjs XML: y-tiptap writes an element's attributes and reads an
 * element back with no marks, so a mark on an inline node (a field or a
 * footnote reference inside a bookmark, a comment's range over a picture) was
 * gone after any save that went through the room -- 38 bookmarks of a Word
 * file, its NOTEREF targets with them. A page states such a mark on the atom
 * (`marks`), as the editor holds it; the room states it as the atom's
 * `roomMarks` attribute, and only the room: the editor keeps the two equal
 * (inlineAtomRoomMarks.ts), the API writes the attribute when it seeds a room
 * and reads it back as marks (document_page_causal_crdt), and a stored body
 * never keeps it (document_editor_schema folds it into the marks).
 *
 * Which marks: every mark of an atom listed in document-atom-room-marks.json
 * (the API reads the same file) except those another carrier already keeps
 * for that atom -- its run formatting (runStyle), its comment ranges
 * (commentRanges), its tracked insertion (trackedInsertion); a hard break has
 * its own run format (docxRunMarks) and carries none here. The form is one
 * list of `{type, attrs}` in the API's order (by type, then by Python's
 * `json.dumps(attrs, sort_keys=True)`), a null-default attribute left out:
 * what the API's projection says of the same marks, so both sides digest the
 * same body.
 */
import rules from "./document-atom-room-marks.json";
import nullDefaults from "./document-canonical-null-attributes.json";
import { compareStringsByCodePoint, pythonDefaultSortedJson } from "./python-canonical-json";

export const ROOM_MARKS_ATTR = "roomMarks";

export type RoomMark = { type: string; attrs: Record<string, unknown> };

const CARRIERS: ReadonlySet<string> = new Set(rules.carriers);
const OWNED: ReadonlyMap<string, ReadonlySet<string>> = new Map(
  Object.entries(rules.ownedMarks as Record<string, string[]>).map(([type, marks]) => [type, new Set(marks)]),
);
const NULL_MARK_DEFAULTS: ReadonlyMap<string, ReadonlySet<string>> = new Map(
  Object.entries(nullDefaults.marks as Record<string, string[]>).map(([type, keys]) => [type, new Set(keys)]),
);
/** Marks one atom states at most (a field inside a few hundred bookmarks is not a document). */
const MAX_ROOM_MARKS = 512;

const record = (value: unknown): value is Record<string, unknown> =>
  Boolean(value && typeof value === "object" && !Array.isArray(value));

/** The atom types that carry their marks as `roomMarks`. */
export const ROOM_MARKS_CARRIER_TYPES: readonly string[] = rules.carriers;

export function isRoomMarksCarrier(nodeType: string): boolean {
  return CARRIERS.has(nodeType);
}

/** Whether a mark of `markType` on a `nodeType` atom rides in `roomMarks`. */
export function roomMarkCarried(nodeType: string, markType: string): boolean {
  return CARRIERS.has(nodeType) && !OWNED.get(nodeType)?.has(markType);
}

/**
 * The carried marks of a `nodeType` atom among `marks` (a page's or the
 * editor's mark JSON, or a room's `roomMarks`) in canonical form, `null` for
 * none. Anything that is not a mark is left out; nothing throws.
 */
export function atomRoomMarks(nodeType: string, marks: unknown): RoomMark[] | null {
  if (!CARRIERS.has(nodeType) || !Array.isArray(marks)) return null;
  const out: { mark: RoomMark; key: string }[] = [];
  for (const mark of marks.slice(0, MAX_ROOM_MARKS)) {
    if (!record(mark) || typeof mark.type !== "string" || !mark.type) continue;
    if (mark.attrs !== undefined && mark.attrs !== null && !record(mark.attrs)) continue;
    if (!roomMarkCarried(nodeType, mark.type)) continue;
    const nulls = NULL_MARK_DEFAULTS.get(mark.type);
    const attrs = Object.fromEntries(Object.entries(record(mark.attrs) ? mark.attrs : {}).filter(([key, value]) =>
      value !== undefined && !(value === null && nulls?.has(key))));
    let key: string;
    try { key = pythonDefaultSortedJson(attrs); } catch { continue; }
    out.push({ mark: { type: mark.type, attrs }, key });
  }
  if (!out.length) return null;
  out.sort((a, b) => compareStringsByCodePoint(a.mark.type, b.mark.type) || compareStringsByCodePoint(a.key, b.key));
  return out.map((entry) => entry.mark);
}

/**
 * `node` (semantic JSON) with no mark on any node but text: what two bodies
 * are compared by. A room written by a browser before roomMarks (or one that
 * has since rewritten an atom) carries no atom marks while the editor's body
 * does; that is no difference the save may refuse. Copy on write.
 */
export function withoutAtomMarks<T>(node: T): T {
  if (Array.isArray(node)) {
    let changed = false;
    const next = node.map((child) => {
      const value = withoutAtomMarks(child);
      if (value !== child) changed = true;
      return value;
    });
    return (changed ? next : node) as T;
  }
  if (!record(node)) return node;
  let next: Record<string, unknown> = node;
  if (node.type !== "text" && node.marks !== undefined) {
    const { marks: _marks, ...rest } = node;
    next = rest;
  }
  if (record(next.attrs) && Object.hasOwn(next.attrs, ROOM_MARKS_ATTR)) {
    const { [ROOM_MARKS_ATTR]: _carried, ...attrs } = next.attrs;
    next = { ...next };
    if (Object.keys(attrs).length) next.attrs = attrs;
    else delete next.attrs;
  }
  if (Array.isArray(next.content)) {
    const content = withoutAtomMarks(next.content);
    if (content !== next.content) next = { ...next, content };
  }
  return next as T;
}
