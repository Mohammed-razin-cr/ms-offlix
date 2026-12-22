/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Generic JSON <-> Yjs mapping so EVERY page window co-edits, not just the
 * ones with a native CRDT binding.
 *
 * Rich text (docs), code and notebook cells have character-level bindings
 * already. The remaining editors — spreadsheet, presentation, PDF
 * annotations — own a plain JSON document, and a whole-document "last save
 * wins" would make two people's simultaneous work destroy each other. This
 * module mirrors that JSON into a Yjs tree so concurrent edits merge at the
 * granularity that matters to the user:
 *
 *   object  -> Y.Map, one entry per key      (different cells / settings merge)
 *   array of {id} -> Y.Map keyed by id + Y.Array of ids for order
 *                    (different slides / annotations merge; reorder is
 *                     last-writer-wins on the order array only)
 *   comment thread -> the same keyed representation, using its message id,
 *                     native Office id, or deterministic legacy position
 *   array (other) -> replaced wholesale       (short primitive lists)
 *   scalar  -> stored as-is                   (same key concurrently = LWW)
 *   collaborative text -> Y.Text              (characters merge; see
 *                     `isCollaborativeTextField`: a slide object's `text`)
 *
 * Only CHANGED paths are written, so an editor re-emitting an unchanged
 * document produces no Yjs update and therefore no network traffic.
 */

import * as Y from "yjs";

import { isWholeValuePath, mayBeWholeValueIndex, mayBeWholeValueKey } from "./whole-value-paths";

export type JsonValue =
  | string
  | number
  | boolean
  | null
  | JsonValue[]
  | { [key: string]: JsonValue };

/** Marks a Y.Map that represents an id-keyed array (see module docs). */
const LIST_MARKER = "__mrn_list__";
const LIST_ORDER = "__mrn_order__";
const LIST_ITEMS = "__mrn_items__";

/**
 * A shape's label as one Y.Text from the shape's creation on (TRIAGE 51).
 *
 * An empty label is no `text` at all in the JSON (`normalizeShapeText`). Its
 * Y.Text was created by the label's first key and deleted with its last
 * character, so two windows typing a first letter into one empty shape each
 * created one and the room kept one window's (only "B" stayed of "A" and
 * "B"), and a window deleting the last character while another typed after
 * it deleted the label with the other's letter in it. A shape's label is
 * therefore created with the shape, empty, by whoever creates the shape (the
 * server for every shape of a room that has none yet), and an emptied label
 * keeps its Y.Text, emptied.
 *
 * The JSON does not change: the keyed list says which of its entries hold
 * such a label (`ABSENT_TEXT_FLAG` + the entry's id, a key of the list map
 * beside its order and items, which no reader of the older model reads), and
 * an entry so flagged reads an empty Y.Text as no text. A label written as
 * "" (an older room's) is not flagged and still reads as "". The server
 * adapter (page_causal_crdt.py) applies the same rule.
 */
const ABSENT_TEXT_FLAG = "__mrn_absent_text__:";
/**
 * The room's labels exist from each shape's creation: a key of the room's
 * `slides` list map the server sets when it seeds or fills the room (behind
 * its switch: a window of the older model reads a flagged empty label as ""
 * and its save of such a deck is refused). Only then does this window create
 * a new shape with its label; it never fills an older shape itself -- two
 * windows doing it at once would race as the first letters did.
 */
const ROOM_LABELS_FROM_CREATION = "__mrn_absent_text__";
/** Set while writing a room whose labels exist from creation. */
let labelsFromCreation = false;

function roomLabelsFromCreation(root: Y.Map<unknown>): boolean {
  const slides = root.get("slides");
  return isListMap(slides) && slides.get(ROOM_LABELS_FROM_CREATION) === true;
}

/** A slide object created with a label that is no text when empty. */
function holdsAbsentText(entry: unknown, itemOf: string | undefined): boolean {
  return labelsFromCreation && itemOf === "blocks" && isPlainObject(entry) && entry.type === "shape" &&
    typeof entry.id === "string" && entry.id.length > 0 &&
    (entry.text === undefined || (typeof entry.text === "string" && entry.text !== ""));
}

/** The keyed list `block` is an entry of says its label is no text when empty. */
function absentTextFlagged(block: Y.Map<unknown>): boolean {
  const items = block.parent;
  const list = items instanceof Y.Map ? items.parent : null;
  const id = block.get("id");
  return isListMap(list) && list.get(LIST_ITEMS) === items && typeof id === "string" &&
    list.get(ABSENT_TEXT_FLAG + id) === true;
}

/** The entry `id` of `list`, read as `json`: an empty flagged label is no text. */
function withAbsentTextHidden(list: Y.Map<unknown>, id: string, entry: unknown, json: JsonValue): JsonValue {
  if (list.get(ABSENT_TEXT_FLAG + id) !== true || !(entry instanceof Y.Map) || !isPlainObject(json)) return json;
  const text = entry.get(COLLABORATIVE_TEXT_KEY);
  if (!(text instanceof Y.Text) || text.length > 0) return json;
  const out: Record<string, JsonValue> = { ...json };
  delete out[COLLABORATIVE_TEXT_KEY];
  // Formatting read back from the empty text is nothing either.
  const kind = formatKindOf(entry);
  if (kind && !entry.has(ownedKey(kind))) delete out[ownedKey(kind)];
  return out;
}

function isPlainObject(value: unknown): value is Record<string, JsonValue> {
  return (
    typeof value === "object" &&
    value !== null &&
    !Array.isArray(value) &&
    Object.getPrototypeOf(value) !== null
  );
}

/** Optional JS object properties are absent on the JSON wire. Never turn
 * an undefined field into an authored null, or treat it as a known peer key. */
function hasJsonProperty(value: Record<string, JsonValue>, key: string): boolean {
  return Object.hasOwn(value, key) && value[key] !== undefined;
}

const COMMENT_MESSAGE_KEYS = new Set([
  "id",
  "text",
  "author",
  "actorId",
  "ts",
  "nativeId",
  "personId",
  "dateTime",
]);

function commentMessageIdentity(
  item: Record<string, JsonValue>,
  index: number,
): string | null {
  if (
    typeof item.text !== "string" ||
    item.text.length === 0 ||
    Object.keys(item).some((key) => hasJsonProperty(item, key) && !COMMENT_MESSAGE_KEYS.has(key))
  ) {
    return null;
  }
  if (typeof item.id === "string" && item.id.length > 0) {
    return `comment:${item.id}`;
  }
  if (typeof item.nativeId === "string" && item.nativeId.length > 0) {
    return `comment:native:${item.nativeId}`;
  }
  if (
    typeof item.actorId === "string" &&
    item.actorId.length > 0 &&
    item.actorId.length <= 200 &&
    typeof item.ts === "number" &&
    Number.isFinite(item.ts)
  ) {
    return `comment:actor:${item.actorId.slice(0, 128)}:${item.ts}`;
  }
  return `comment:legacy:${index}`;
}

/** The stable per-item identities for a mergeable list, or null for LWW arrays. */






let workbookListKeys = false;

export function withWorkbookListKeys<T>(write: () => T): T {
  const held = workbookListKeys;
  workbookListKeys = true;
  try {
    return write();
  } finally {
    workbookListKeys = held;
  }
}

function workbookListIds(value: unknown[], field?: string): string[] | null {
  let ids: string[] | null = null;
  if (field === "columns" && value.every((item) => isPlainObject(item) && Number.isInteger((item as { id?: unknown }).id))) {
    ids = value.map((item) => String((item as { id: number }).id));
  } else if (field === "rowIds" && value.every((item) => typeof item === "string" && item.length > 0)) {
    ids = value as string[];
  }
  return ids && new Set(ids).size === ids.length ? ids : null;
}

function keyedListIds(value: unknown, field?: string): string[] | null {
  // NOTE: an EMPTY array is deliberately decided by the caller using the
  // existing container shape, so a list does not flip representation between
  // empty and non-empty and lose the first concurrently-added item.
  if (!Array.isArray(value) || value.length === 0) return null;
  if (workbookListKeys) {
    const ids = workbookListIds(value, field);
    if (ids) return ids;
  }
  if (field === "thread" && value.every(isPlainObject)) {
    const ids = value.map((item, index) =>
      commentMessageIdentity(item as Record<string, JsonValue>, index),
    );
    if (
      ids.every((id): id is string => id !== null) &&
      new Set(ids).size === ids.length
    ) {
      return ids;
    }
  }
  if (
    value.every(
      (item) =>
        isPlainObject(item) &&
        typeof item.id === "string" &&
        item.id.length > 0,
    )
  ) {
    const ids = value.map((item) => (item as { id: string }).id);
    return new Set(ids).size === ids.length ? ids : null;
  }
  return null;
}

// ---------------------------------------------------------------------------
// Collaborative text
//
// Two people typing into the same slide text box used to be last-writer-wins
// on the whole string: each keystroke rewrote `text`, so one person's words
// vanished under the other's next key. Those strings are stored as Y.Text
// instead, and every write is a character splice, so concurrent typing keeps
// both people's characters.
//
// The policy is deliberately narrow and structural: the `text` key of an
// entry of an id-keyed list named `blocks` (a presentation slide's objects —
// text boxes and shapes). Other `text` keys — PDF annotations, comment
// thread messages — stay scalars: their editors replace them whole, and a
// different wire shape there would be a model change for those rooms.
//
// The server adapter (apps/api/app/services/page_causal_crdt.py) applies the
// same policy; the two must stay in step.
// ---------------------------------------------------------------------------

const COLLABORATIVE_TEXT_KEY = "text";








const TABLE_ROWS = "\u0000rows";
const TABLE_ROW = "\u0000row";
const TABLE_CELL = "\u0000cell";
const COLLABORATIVE_TEXT_LISTS: ReadonlySet<string> = new Set(["blocks", TABLE_CELL]);

/** The context of `key`'s value in a map that is an entry of `itemOf`: a
 *  slide object's `rows` (a table's; another object's rows hold scalars, on
 *  which the context changes nothing), or nothing. The server adapter
 *  (page_causal_crdt.py) reads the same structure. */
function childArrayContext(key: string, itemOf: string | undefined): string | undefined {
  return key === "rows" && itemOf === "blocks" ? TABLE_ROWS : undefined;
}

/** The context of an entry of an array whose context is `context`. */
function arrayEntryContext(context: string | undefined): string | undefined {
  return context === TABLE_ROWS ? TABLE_ROW : context === TABLE_ROW ? TABLE_CELL : undefined;
}

/** `key` belongs to an object that is an entry of the keyed list `itemOf`. */
function isCollaborativeTextField(key: string, itemOf: string | undefined): boolean {
  return key === COLLABORATIVE_TEXT_KEY && itemOf !== undefined &&
    COLLABORATIVE_TEXT_LISTS.has(itemOf);
}

const isHighSurrogate = (code: number) => code >= 0xd800 && code <= 0xdbff;
const isLowSurrogate = (code: number) => code >= 0xdc00 && code <= 0xdfff;

/** One contiguous edit of `base`: replace [start, end) with `insert`. */
export interface TextSplice {
  start: number;
  end: number;
  insert: string;
}

/**
 * The single splice turning `from` into `to` (common prefix and suffix
 * removed). Offsets are UTF-16 code units — the unit of both JS strings and
 * Y.Text — and never fall between the two halves of a surrogate pair, so a
 * concurrent edit can not be spliced into the middle of an emoji.
 */
export function textSplice(from: string, to: string): TextSplice {
  const limit = Math.min(from.length, to.length);
  let prefix = 0;
  while (prefix < limit && from.charCodeAt(prefix) === to.charCodeAt(prefix)) prefix += 1;
  if (prefix > 0 && isHighSurrogate(from.charCodeAt(prefix - 1)) &&
      (prefix < from.length || prefix < to.length)) {
    // The pair's high halves agree but its low halves (or presence) differ.
    prefix -= 1;
  }
  let suffix = 0;
  while (suffix < limit - prefix &&
    from.charCodeAt(from.length - 1 - suffix) === to.charCodeAt(to.length - 1 - suffix)) {
    suffix += 1;
  }
  if (suffix > 0 && isLowSurrogate(from.charCodeAt(from.length - suffix))) {
    // The suffix starts on a low half whose high half differs.
    suffix -= 1;
  }
  return {
    start: prefix,
    end: from.length - suffix,
    insert: to.slice(prefix, to.length - suffix),
  };
}

const isNoopSplice = (splice: TextSplice) => splice.start === splice.end && splice.insert === "";

function applySplices(base: string, splices: readonly TextSplice[]): string {
  let out = "";
  let at = 0;
  for (const splice of splices) {
    out += base.slice(at, splice.start) + splice.insert;
    at = splice.end;
  }
  return out + base.slice(at);
}

/**
 * Whether `splice`'s place in `base` is a guess: its inserted letters include
 * a letter of `base` right around it, so the common prefix or suffix that
 * placed it could have matched that letter instead of one it inserted (the
 * letter Q of four words typed at one place, TRIAGE 47).
 */
function spliceAnchorAmbiguous(base: string, splice: TextSplice): boolean {
  if (!splice.insert) return false;
  const reach = Math.max(1, splice.insert.length);
  const around = base.slice(Math.max(0, splice.start - reach), splice.start) +
    base.slice(splice.end, Math.min(base.length, splice.end + reach));
  for (const letter of splice.insert) if (around.includes(letter)) return true;
  return false;
}

/**
 * Whether the one splice between `from` and `to` could stand at another place
 * and give the same text: read with the longest common prefix first
 * (`textSplice`) and with the longest common suffix first, it starts at
 * different places -- its letters meet the same letters at its edge ("Q"
 * typed before a "Q"), and which of them it follows is a guess (TRIAGE 47).
 */
function spliceSlides(from: string, to: string): boolean {
  if (from === to) return false;
  const byPrefix = textSplice(from, to);
  let suffix = 0;
  const most = Math.min(from.length, to.length);
  while (suffix < most && from.charCodeAt(from.length - 1 - suffix) === to.charCodeAt(to.length - 1 - suffix)) suffix += 1;
  let prefix = 0;
  while (prefix < most - suffix && from.charCodeAt(prefix) === to.charCodeAt(prefix)) prefix += 1;
  if (prefix === byPrefix.start) return false;
  // Only a letter or digit it could follow instead is a word it could cut;
  // sliding over a space or a mark ("brave " before or after the space)
  // changes nothing anyone typed.
  const slid = from.slice(Math.min(prefix, byPrefix.start), Math.max(prefix, byPrefix.start));
  return /[\p{L}\p{N}]/u.test(slid);
}

/** Whether the one splice from `from` to `to` (another member's change, read
 *  off the two texts) is a guess (`spliceSlides`) near `edit`, a splice of `from`. */
export function textSpliceIsGuessNear(from: string, to: string, edit: TextSplice): boolean {
  if (!spliceSlides(from, to)) return false;
  const peer = textSplice(from, to);
  const reach = peer.insert.length + edit.insert.length + 1;
  return edit.end >= peer.start - reach && edit.start <= peer.end + reach;
}

/** Whether writing `to` over `from` as the one splice between them puts a
 *  letter where a comparison guessed it (`spliceSlides`). */
function spliceIsGuess(from: string, to: string): boolean {
  return spliceSlides(from, to);
}

/** Whether the one splice between `from` and `to` is placed by a guess: a key
 *  read that way, with no caret to say where it went, is not written as typed
 *  at that place (TRIAGE 47). */
export function textSpliceIsGuess(from: string, to: string): boolean {
  return spliceSlides(from, to);
}





















export function mergeText3(base: string, mine: string, theirs: string): string | null {
  if (mine === theirs) return mine;
  if (theirs === base) return mine;
  if (mine === base) return theirs;
  const a = textSplice(base, mine);
  const b = textSplice(base, theirs);
  if (isNoopSplice(a)) return theirs;
  if (isNoopSplice(b)) return mine;
  if (a.start === b.start && a.end === b.end) {
    if (a.insert.startsWith(b.insert)) return mine;
    if (b.insert.startsWith(a.insert)) return theirs;
  }
  const [first, second] = [a, b].sort((left, right) =>
    left.start - right.start || left.end - right.end ||
    (left.insert < right.insert ? -1 : left.insert > right.insert ? 1 : 0));
  if (first.end >= second.start && (spliceAnchorAmbiguous(base, a) || spliceAnchorAmbiguous(base, b))) return null;
  // Sorting puts an insertion at a range's start before that range, so these
  // touch without overlapping and are applied as two splices.
  if (first.end <= second.start) return applySplices(base, [first, second]);
  // Overlap. An insertion strictly inside the other's range keeps its text.
  // (`first` can not be the insertion here: it would sort before `second`.)
  if (second.start === second.end) {
    return applySplices(base, [{ start: first.start, end: first.end, insert: first.insert + second.insert }]);
  }
  const end = Math.max(first.end, second.end);
  const insert = first.insert === second.insert ? first.insert : first.insert + second.insert;
  return applySplices(base, [{ start: first.start, end, insert }]);
}

/**
 * Convert every collaborative text a legacy room still holds as a scalar into
 * a Y.Text of the same string. The JSON projection does not change.
 *
 * A writer runs this once when it joins a room, in a transaction its personal
 * history does not capture: the conversion is nobody's edit, so undoing the
 * first keystroke in a legacy box removes that keystroke instead of reverting
 * the box to its scalar (and with it every character a peer typed since).
 */
export function upgradeCollaborativeText(target: Y.Map<unknown>): boolean {
  let touched = false;
  const visit = (value: unknown, field?: string, itemOf?: string) => {
    if (isListMap(value)) {
      const items = value.get(LIST_ITEMS);
      if (!(items instanceof Y.Map)) return;
      for (const item of Array.from(items.values())) visit(item, undefined, field);
      return;
    }
    if (value instanceof Y.Map) {
      for (const [key, child] of Array.from(value.entries())) {
        if (typeof child === "string" && isCollaborativeTextField(key, itemOf)) {
          value.set(key, new Y.Text(child));
          touched = true;
        } else if (child instanceof Y.Array) {
          visit(child, key, childArrayContext(key, itemOf));
        } else {
          visit(child, key);
        }
      }
      return;
    }
    if (value instanceof Y.Array) {
      const entryOf = arrayEntryContext(itemOf);
      for (const child of value.toArray()) visit(child, undefined, entryOf);
    }
  };
  visit(target);
  return touched;
}

/** Apply the splice turning the Y.Text's current string into `next`. */
/** Where each of `splices` (of one text, in order, disjoint) puts its
 *  letters in the text they make. */
function spliceTargets(splices: readonly TextSplice[]): number[] {
  const out: number[] = [];
  let shift = 0;
  for (const splice of splices) {
    out.push(splice.start + shift);
    shift += splice.insert.length - (splice.end - splice.start);
  }
  return out;
}










let insertFormatting: Formatting | null = null;

/**
 * `words` inserted at `at` of `text`, with the formatting they have at
 * `target` of the words being written (`insertFormatting`): run by run, each
 * with its own, left to right -- so each letter follows the one before it and
 * no formatting mark comes between them (a paste of words in two formats
 * too). Plain when no formatting is being written or `target` is unknown.
 */
function insertFormatted(text: Y.Text, at: number, words: string, target: number | null): void {
  const units = insertFormatting?.units;
  if (!units || target === null || target < 0 || target + words.length > units.length) {
    text.insert(at, words);
    return;
  }
  let from = 0;
  while (from < words.length) {
    const key = stableJson((units[target + from] ?? {}) as JsonValue);
    let to = from + 1;
    while (to < words.length && stableJson((units[target + to] ?? {}) as JsonValue) === key) to += 1;
    text.insert(at + from, words.slice(from, to), { ...(units[target + from] ?? {}) });
    from = to;
  }
}

/** `splices` (of the text's current words, in order, disjoint) written at
 *  their places, the last first so each index still holds; `targets`: where
 *  each one's letters stand in the words being written (their formatting). */
function writeSplices(text: Y.Text, splices: readonly TextSplice[], targets?: readonly number[]): boolean {
  let touched = false;
  for (let index = splices.length - 1; index >= 0; index -= 1) {
    const splice = splices[index];
    if (splice.end > splice.start) { text.delete(splice.start, splice.end - splice.start); touched = true; }
    if (splice.insert) {
      insertFormatted(text, splice.start, splice.insert, targets ? targets[index]! : null);
      touched = true;
    }
  }
  return touched;
}

export function spliceYText(text: Y.Text, next: string): boolean {
  const current = text.toString();
  if (current === next) return false;
  const { start, end, insert } = textSplice(current, next);
  if (end > start) text.delete(start, end - start);
  // Its letters stand at `start` of `next` too (the common prefix).
  if (insert) insertFormatted(text, start, insert, start);
  return true;
}

// ---------------------------------------------------------------------------
// Exact text positions
//
// A splice found by comparing two strings (`textSplice`) can only guess where
// an edit was made when the characters around it repeat ("aa" -> "aaa"), and
// a caret carried across a change by that guess lands on the wrong side of a
// peer's characters. Two people typing in one text box then scrambled each

// caret left the caret where it was, and the next keys went into the middle
// of what had just been typed. These helpers carry positions exactly: a
// peer's change arrives as the Y.Text's own delta, and this member's
// keystroke is written where it was typed (`CollaborativeTextEdit`).
// ---------------------------------------------------------------------------

/** One step of a Y.Text delta, reduced to characters (formatting-only
 *  changes are retains). */
export type CollaborativeTextDeltaOp = { retain: number } | { insert: string } | { delete: number };

/** A peer's change of one collaborative text, at its JSON path
 *  (e.g. ["slides", slideId, "blocks", blockId, "text"]). */
export interface CollaborativeTextChange {
  path: readonly string[];
  delta: readonly CollaborativeTextDeltaOp[];
}

/** This member's edit of one collaborative text: `base` with
 *  [start, end) replaced by `insert`, exactly where it was typed. */
export interface CollaborativeTextEdit {
  base: string;
  start: number;
  end: number;
  insert: string;
  /** Keys typed at more than one place of `base` before one publication: each
   * place's change exactly (base coordinates, in order, disjoint), of which
   * [start, end) / `insert` is the covering one. Written place by place, not
   * as the covering splice, so the letters between keep their identity. */
  splices?: readonly TextSplice[];
  /**
   * An edit placed by its words, not typed (an AI rewrite and its undo,
   * TRIAGE 49): written only where every one of its splices keeps its place
   * over what a collaborator changed since `base`; one that falls on such a
   * change is never merged by comparing texts -- the room keeps its words and
   * the writer is told (`onAmbiguousText`), whatever it would choose.
   */
  strict?: boolean;
}

/**
 * `splices` of `base` moved onto `onto`, a text a collaborator changed from
 * `base` (each kept against the characters around it, as a key typed on
 * `base` is carried); null when any of them falls on that change, or where
 * the change's place is a guess near it (TRIAGE 47, 49).
 */
export function rebaseTextSplices(base: string, splices: readonly TextSplice[], onto: string): TextSplice[] | null {
  if (onto === base) return splices.map((splice) => ({ ...splice }));
  // A change at the very edge of a word the rewrite writes is a change of
  // that word ("brown" -> "brownish" against "brown" -> "red"): kept apart,
  // it would make a word of the two ("redish").
  const peer = textSplice(base, onto);
  const wordy = (char: string | undefined) => char !== undefined && /[\p{L}\p{M}\p{N}_]/u.test(char);
  for (const splice of splices) {
    const touchesEnd = peer.start === splice.end &&
      (wordy(base[splice.end - 1]) || wordy(splice.insert.slice(-1))) && (wordy(peer.insert[0]) || wordy(base[peer.end]));
    const touchesStart = peer.end === splice.start &&
      (wordy(base[splice.start]) || wordy(splice.insert[0])) && (wordy(peer.insert.slice(-1)) || wordy(base[peer.start - 1]));
    if (touchesEnd || touchesStart) return null;
  }
  const moved = splices.map((splice) => rebaseTextEdit({ base, ...splice }, onto));
  return moved.every((splice): splice is TextSplice => splice !== null) ? moved : null;
}

/**
 * The changes a chain of edits made to `base`, each edit of the text the one
 * before left (`edits`' positions are in that text), as splices of `base`:
 * each run of characters the chain inserted and of base characters it
 * deleted, at its place. Exact, from the positions the edits were typed at:
 * no string comparison guesses where a letter went (TRIAGE 47: chained keys
 * collapsed by `textSplice` put "QW" typed before "QZ" after its Q, and a
 * collaborator's late Z came out between them). Null when an edit is not of
 * the text the one before left.
 */
export function composeTextEditChain(
  base: string,
  edits: ReadonlyArray<{ start: number; end: number; insert: string }>,
): TextSplice[] | null {
  // Each character of the text as the chain leaves it: its index in `base`,
  // or -1 with the character when the chain inserted it.
  // UTF-16 units, as the edits' positions count them.
  let units: Array<{ from: number; char: string }> = base.split("").map((char, from) => ({ from, char }));
  for (const edit of edits) {
    if (edit.start < 0 || edit.start > edit.end || edit.end > units.length) return null;
    const inserted = edit.insert.split("").map((char) => ({ from: -1, char }));
    units = [...units.slice(0, edit.start), ...inserted, ...units.slice(edit.end)];
  }
  const out: TextSplice[] = [];
  let at = 0;
  let pending: TextSplice | null = null;
  for (const unit of units) {
    if (unit.from < 0) {
      pending ??= { start: at, end: at, insert: "" };
      pending.insert += unit.char;
      continue;
    }
    if (unit.from < at) return null;
    if (unit.from > at) {
      pending ??= { start: at, end: at, insert: "" };
      pending.end = unit.from;
    }
    if (pending) out.push(pending);
    pending = null;
    at = unit.from + 1;
  }
  if (at < base.length) {
    pending ??= { start: at, end: at, insert: "" };
    pending.end = base.length;
  }
  if (pending) out.push(pending);
  return out;
}

/** `edit` applied to its base. */
export function applyCollaborativeTextEdit(edit: CollaborativeTextEdit): string {
  return edit.base.slice(0, edit.start) + edit.insert + edit.base.slice(edit.end);
}

function validTextEdit(edit: CollaborativeTextEdit, previous: unknown, next: string): boolean {
  return edit.base === previous && ownTextEdit(edit, next);
}

/** `edit` is exactly the change from its own base to `next`. */
function ownTextEdit(edit: CollaborativeTextEdit, next: string): boolean {
  return edit.start >= 0 && edit.start <= edit.end && edit.end <= edit.base.length &&
    applyCollaborativeTextEdit(edit) === next;
}

/**
 * The text an author's edit was typed on when it is not the base the caller
 * measured the change from: a peer's characters reached the room (and moved
 * its base on) before the editor showed them, and a key typed meanwhile was
 * typed on the text without them. Null when the edit is of `previous` (or is
 * not exactly the change to `next`).
 */
function staleEditBase(edit: CollaborativeTextEdit | undefined, previous: unknown, next: string): string | null {
  return rebaseStaleTextEdits && edit && edit.base !== previous && ownTextEdit(edit, next) ? edit.base : null;
}

/**
 * `edit` (of its own base) moved onto `room`, which a peer changed from that
 * base: the peer's change is taken as one splice of the base, and the edit
 * keeps its place against the characters around it. An edit at the very
 * place a peer inserted goes before the peer's characters (the caret rule of
 * `mapIndexThroughTextDelta`). Null when the two changes overlap.
 */
function rebaseTextEdit(edit: CollaborativeTextEdit, room: string): TextSplice | null {
  const peer = textSplice(edit.base, room);
  if (isNoopSplice(peer)) return { start: edit.start, end: edit.end, insert: edit.insert };
  // Where the peer's change is was read off the two texts: near this edit,
  // with the peer's letters around it, that is a guess (TRIAGE 47).
  if (textSpliceIsGuessNear(edit.base, room, edit)) return null;
  if (edit.end <= peer.start) return { start: edit.start, end: edit.end, insert: edit.insert };
  if (edit.start >= peer.end && !(edit.start === peer.start)) {
    const shift = peer.insert.length - (peer.end - peer.start);
    return { start: edit.start + shift, end: edit.end + shift, insert: edit.insert };
  }
  return null;
}

/**
 * The edits a publication writes exactly, by the room text they edit:
 * several notes of one text (keys typed before one publication) as one edit
 * of the first one's base, when each is of the text the one before left;
 * a text whose notes do not chain is left to the string comparison.
 */
export function collaborativeTextEditsFor(
  root: Y.Map<unknown>,
  noted: ReadonlyArray<CollaborativeTextEdit & { path: readonly string[] }>,
): Map<Y.Text, CollaborativeTextEdit> | undefined {
  const chains = new Map<Y.Text, { base: string; text: string; edits: TextSplice[]; own?: readonly TextSplice[]; strict: boolean } | null>();
  for (const { path, ...edit } of noted) {
    const text = collaborativeTextAt(root, path);
    if (!text) continue;
    if (!ownTextEdit(edit, applyCollaborativeTextEdit(edit))) continue;
    const chain = chains.get(text);
    if (chain === null) continue;
    const step = { start: edit.start, end: edit.end, insert: edit.insert };
    if (chain === undefined) {
      chains.set(text, { base: edit.base, text: applyCollaborativeTextEdit(edit), edits: [step], own: edit.splices, strict: edit.strict === true });
    } else if (chain.text === edit.base) {
      chain.text = applyCollaborativeTextEdit(edit); chain.edits.push(step); chain.own = undefined;
      chain.strict ||= edit.strict === true;
    } else chains.set(text, null);
  }
  let out: Map<Y.Text, CollaborativeTextEdit> | undefined;
  for (const [text, chain] of chains) {
    if (!chain) continue;
    // Where each key was typed, not where a comparison of the two texts
    // would put them (TRIAGE 47).
    // One edit placed by its words keeps them as it gave them (an AI
    // rewrite's word splices, TRIAGE 49); a chain of keys is composed.
    const splices = chain.own && chain.edits.length === 1 ? [...chain.own] : composeTextEditChain(chain.base, chain.edits);
    if (!splices || splices.length === 0) continue;
    const first = splices[0], last = splices[splices.length - 1];
    const start = first.start, end = last.end;
    const insert = chain.text.slice(start, chain.text.length - (chain.base.length - end));
    (out ??= new Map()).set(text, {
      base: chain.base, start, end, insert, ...(splices.length > 1 ? { splices } : {}), ...(chain.strict ? { strict: true } : {}),
    });
  }
  return out;
}

/** `base` with `delta` applied; null when the delta is not of `base`. */
export function applyCollaborativeTextDelta(
  base: string,
  delta: readonly CollaborativeTextDeltaOp[],
): string | null {
  let out = "";
  let at = 0;
  for (const op of delta) {
    if ("retain" in op) {
      if (at + op.retain > base.length) return null;
      out += base.slice(at, at + op.retain);
      at += op.retain;
    } else if ("insert" in op) {
      out += op.insert;
    } else {
      if (at + op.delete > base.length) return null;
      at += op.delete;
    }
  }
  return out + base.slice(at);
}

/**
 * Where `index` of the text before `delta` stands after it. A peer's
 * insertion exactly at `index` goes after it (`stickRight` false: a caret
 * stays behind this member's own last character, so each person's words
 * stay together) or before it (`stickRight`: the start of a selection does
 * not take in what a peer typed at its edge). Inside a deleted range the
 * index moves to where the range was.
 */
export function mapIndexThroughTextDelta(
  index: number,
  delta: readonly CollaborativeTextDeltaOp[],
  stickRight = false,
): number {
  let old = 0;
  let mapped = index;
  for (const op of delta) {
    if (old > index) break;
    if ("retain" in op) {
      old += op.retain;
    } else if ("insert" in op) {
      if (old < index || (old === index && stickRight)) mapped += op.insert.length;
    } else {
      const end = old + op.delete;
      mapped -= Math.max(0, Math.min(end, index) - old);
      old = end;
    }
  }
  return mapped;
}

/**
 * The collaborative text changes a room transaction made, read from its
 * events (they are only readable while the events are dispatched). A text
 * whose change is not a plain character delta is left out.
 */












export function withUndrawnDelivery(current: JsonValue, source: JsonValue, delivered: JsonValue): JsonValue {
  return undrawn(current, source, delivered)[0];
}

/** [the result, whether `current` is exactly `source`]. One walk: a part is
 * compared once, on the way down. `delivered` undefined: the delivery took
 * the part out. */
function undrawn(current: JsonValue, source: JsonValue, delivered: JsonValue | undefined): [JsonValue, boolean] {
  if (current === source) return [delivered ?? current, true];
  if (current === null || typeof current !== "object" || source === null || typeof source !== "object") {
    return Object.is(current, source) ? [delivered ?? current, true] : [current, false];
  }
  if (Array.isArray(current)) {
    if (!Array.isArray(source)) return [current, false];
    const deliveredList = Array.isArray(delivered) ? delivered : [];
    const idOf = (entry: JsonValue) => isPlainObject(entry) && typeof entry.id === "string" ? entry.id : null;
    const keyed = current.length > 0 && current.every((entry) => idOf(entry) !== null);
    const sourceById = new Map<string, number>();
    const deliveredById = new Map<string, JsonValue>();
    if (keyed) {
      source.forEach((entry, at) => { const id = idOf(entry); if (id !== null) sourceById.set(id, at); });
      for (const entry of deliveredList) { const id = idOf(entry); if (id !== null) deliveredById.set(id, entry); }
    }
    let same = current.length === source.length;
    let changed = false;
    const out = current.map((entry, at) => {
      const id = keyed ? idOf(entry)! : null;
      const sourceAt = id !== null ? sourceById.get(id) : at;
      if (sourceAt === undefined || sourceAt >= source.length) { same = false; return entry; }
      if (sourceAt !== at) same = false;
      const now = id !== null ? deliveredById.get(id) : deliveredList[at];
      const [next, entrySame] = undrawn(entry, source[sourceAt]!, now);
      if (!entrySame) same = false;
      if (next !== entry) changed = true;
      return next;
    });
    if (same && delivered !== undefined) return [delivered, true];
    return [changed ? out : current, same];
  }
  if (!isPlainObject(current) || !isPlainObject(source)) return [current, false];
  const deliveredRecord = isPlainObject(delivered) ? delivered : undefined;
  const keys = Object.keys(current);
  let same = keys.length === Object.keys(source).length;
  let changed = false;
  const out: Record<string, JsonValue> = {};
  for (const key of keys) {
    const value = current[key]!;
    if (!hasJsonProperty(source, key)) { same = false; out[key] = value; continue; }
    const now = deliveredRecord && hasJsonProperty(deliveredRecord, key) ? deliveredRecord[key] : undefined;
    const [next, keySame] = undrawn(value, source[key]!, now);
    if (!keySame) same = false;
    if (keySame && now === undefined && deliveredRecord) { changed = true; continue; } // the delivery took it out
    if (next !== value) changed = true;
    out[key] = next;
  }
  if (same && delivered !== undefined) return [delivered, true];
  // A field the delivery brought that the editor was not handed (nor holds) is
  // the delivery's, however else the editor changed the object meanwhile: a
  // collaborator's Georgia on a whole box, the slow editor's autofit refitting
  
  // editor's own and the room lost the face).
  if (deliveredRecord) {
    for (const key of Object.keys(deliveredRecord)) {
      if (hasJsonProperty(current, key) || hasJsonProperty(source, key)) continue;
      out[key] = deliveredRecord[key]!;
      changed = true;
    }
  }
  return [changed ? out : current, same];
}

/**
 * `next` with every part equal to the same part of `reference` taken from
 * `reference` itself (a list's entries matched by their `id` where they have
 * one, else by position). A merge builds its result afresh; handed on as it
 * is, every slide of a deck read as changed and the window read and drew the
 * whole deck again at each collaborator's key. `next` is not changed.
 */
export function shareUnchangedJson<T>(next: T, reference: unknown): T {
  if (Object.is(next, reference)) return reference as T;
  if (next === null || reference === null || typeof next !== "object" || typeof reference !== "object") return next;
  if (Array.isArray(next)) {
    if (!Array.isArray(reference)) return next;
    const byId = new Map<string, unknown>();
    for (const entry of reference) {
      const id = entry !== null && typeof entry === "object" && !Array.isArray(entry) ? (entry as { id?: unknown }).id : undefined;
      if (typeof id === "string" && !byId.has(id)) byId.set(id, entry);
    }
    let same = next.length === reference.length;
    let changed = false;
    const out = next.map((entry, at) => {
      const id = entry !== null && typeof entry === "object" && !Array.isArray(entry) ? (entry as { id?: unknown }).id : undefined;
      const counterpart = typeof id === "string" && byId.has(id) ? byId.get(id) : reference[at];
      const shared = shareUnchangedJson(entry, counterpart);
      if (shared !== reference[at]) same = false;
      if (shared !== entry) changed = true;
      return shared;
    });
    if (same) return reference as T;
    return (changed ? out : next) as T;
  }
  if (Array.isArray(reference)) return next;
  const nextRecord = next as Record<string, unknown>;
  const referenceRecord = reference as Record<string, unknown>;
  const keys = Object.keys(nextRecord);
  let same = keys.length === Object.keys(referenceRecord).length;
  let changed = false;
  const out: Record<string, unknown> = {};
  for (const key of keys) {
    const has = Object.prototype.hasOwnProperty.call(referenceRecord, key);
    const shared = has ? shareUnchangedJson(nextRecord[key], referenceRecord[key]) : nextRecord[key];
    if (!has || shared !== referenceRecord[key]) same = false;
    if (shared !== nextRecord[key]) changed = true;
    out[key] = shared;
  }
  if (same) return reference as T;
  return (changed ? out : next) as T;
}

/**
 * One text delta that does what `first` then `second` do (operational
 * composition of retain / insert / delete). A delivery that stands for
 * several of a room's updates hands each text's changes over as one delta
 * from what the editor last had to what it gets now.
 */
export function composeCollaborativeTextDeltas(
  first: readonly CollaborativeTextDeltaOp[],
  second: readonly CollaborativeTextDeltaOp[],
): CollaborativeTextDeltaOp[] {
  type Op = CollaborativeTextDeltaOp;
  const lengthOf = (op: Op) => ("retain" in op ? op.retain : "delete" in op ? op.delete : op.insert.length);
  const take = (ops: Op[], at: { i: number; offset: number }, max: number): Op | null => {
    const op = ops[at.i];
    if (!op) return null;
    const rest = lengthOf(op) - at.offset;
    const n = Math.min(rest, max);
    const piece: Op = "retain" in op ? { retain: n } : "delete" in op ? { delete: n }
      : { insert: op.insert.slice(at.offset, at.offset + n) };
    if (n === rest) { at.i += 1; at.offset = 0; } else at.offset += n;
    return piece;
  };
  const a = first.filter((op) => lengthOf(op) > 0) as Op[];
  const b = second.filter((op) => lengthOf(op) > 0) as Op[];
  const atA = { i: 0, offset: 0 }, atB = { i: 0, offset: 0 };
  const out: Op[] = [];
  const push = (op: Op) => {
    const last = out[out.length - 1];
    if (last && "retain" in last && "retain" in op) last.retain += op.retain;
    else if (last && "delete" in last && "delete" in op) last.delete += op.delete;
    else if (last && "insert" in last && "insert" in op) out[out.length - 1] = { insert: last.insert + op.insert };
    else out.push({ ...op } as Op);
  };
  while (atA.i < a.length || atB.i < b.length) {
    const nextB = b[atB.i];
    if (nextB && "insert" in nextB) { push(take(b, atB, Infinity)!); continue; }
    const nextA = a[atA.i];
    if (nextA && "delete" in nextA) { push(take(a, atA, Infinity)!); continue; }
    const restA = nextA ? lengthOf(nextA) - atA.offset : Infinity;
    const restB = nextB ? lengthOf(nextB) - atB.offset : Infinity;
    const n = Math.min(restA, restB);
    if (n === Infinity) break;
    const opA: Op = nextA ? take(a, atA, n)! : { retain: n };
    const opB: Op = nextB ? take(b, atB, n)! : { retain: n };
    if ("retain" in opB) push(opA);
    else if ("retain" in opA) push({ delete: n });
    // a deletion of what `first` inserted: neither is left
  }
  while (out.length && "retain" in out[out.length - 1]) out.pop();
  return out;
}

/** Several deliveries' changes as one: each text once, its deltas composed in order. */
export function composeCollaborativeTextChanges(
  changes: readonly CollaborativeTextChange[],
): CollaborativeTextChange[] {
  const byPath = new Map<string, CollaborativeTextChange>();
  for (const change of changes) {
    const key = change.path.join("\u0000");
    const seen = byPath.get(key);
    byPath.set(key, seen ? { path: seen.path, delta: composeCollaborativeTextDeltas(seen.delta, change.delta) } : change);
  }
  return [...byPath.values()];
}

export function collaborativeTextChanges(events: readonly Y.YEvent<never>[]): CollaborativeTextChange[] {
  const out: CollaborativeTextChange[] = [];
  for (const event of events) {
    const target: unknown = event.target;
    if (!(target instanceof Y.Text)) continue;
    // `event.path` runs from the observed root to the text itself.
    const path = (event.path as Array<string | number>).filter((key) => key !== LIST_ITEMS).map(String);
    if (path[path.length - 1] !== COLLABORATIVE_TEXT_KEY) continue;
    const delta: CollaborativeTextDeltaOp[] = [];
    let plain = true;
    for (const op of event.delta as Array<{ insert?: unknown; retain?: number; delete?: number }>) {
      if (typeof op.retain === "number") delta.push({ retain: op.retain });
      else if (typeof op.delete === "number") delta.push({ delete: op.delete });
      else if (typeof op.insert === "string") delta.push({ insert: op.insert });
      else { plain = false; break; }
    }
    if (plain) out.push({ path, delta });
  }
  return out;
}

/** The room's collaborative text at a JSON `path`, or null. */
export function collaborativeTextAt(root: Y.Map<unknown>, path: readonly string[]): Y.Text | null {
  const node = sharedNodeAt(root, path);
  return node instanceof Y.Text ? node : null;
}

/** The room's shared value at a JSON `path` (keyed lists by id, plain
 *  arrays -- a table's rows and cells -- by index), or undefined. */
function sharedNodeAt(root: Y.Map<unknown>, path: readonly string[]): unknown {
  let node: unknown = root;
  for (const key of path) {
    if (node instanceof Y.Array) {
      const index = /^(0|[1-9]\d*)$/.test(key) ? Number(key) : -1;
      if (index < 0 || index >= node.length) return undefined;
      node = node.get(index);
      continue;
    }
    if (!(node instanceof Y.Map)) return undefined;
    const map = isListMap(node) ? node.get(LIST_ITEMS) : node;
    if (!(map instanceof Y.Map)) return undefined;
    node = map.get(key);
  }
  return node;
}

/**
 * The text container at `path` -- a slide object (`[…, "blocks", id]`) or a
 * table cell (`[…, "blocks", id, "rows", row, column]`) -- and the context
 * its map is written in, or null.
 */
function textContainerAt(root: Y.Map<unknown>, path: readonly string[]): { map: Y.Map<unknown>; itemOf: string } | null {
  const n = path.length;
  const itemOf = n >= 2 && path[n - 2] === "blocks" ? "blocks"
    : n >= 5 && path[n - 3] === "rows" && path[n - 5] === "blocks" ? TABLE_CELL
    : null;
  if (!itemOf) return null;
  const node = sharedNodeAt(root, path);
  return node instanceof Y.Map && !isListMap(node) ? { map: node, itemOf } : null;
}

/** Whether two text containers hold the same words formatted alike: per
 * character (runs split differently but styled the same are alike), else
 * as the same values. */
function sameFormattedWords(left: Record<string, JsonValue>, right: Record<string, JsonValue>): boolean {
  if (!jsonEquals(left[COLLABORATIVE_TEXT_KEY] ?? null, right[COLLABORATIVE_TEXT_KEY] ?? null)) return false;
  const a = encodeFormatting(left);
  const b = encodeFormatting(right);
  if (a && b) {
    return a.kind === b.kind && a.units.length === b.units.length &&
      a.units.every((unit, index) => stableJson(unit as JsonValue) === stableJson(b.units[index] as JsonValue)) &&
      stableJson((a.tail ?? null) as JsonValue) === stableJson((b.tail ?? null) as JsonValue);
  }
  return !a && !b && jsonEquals(left[RUNS_KEY] ?? null, right[RUNS_KEY] ?? null) &&
    jsonEquals(left[PARAGRAPHS_KEY] ?? null, right[PARAGRAPHS_KEY] ?? null);
}















export function writeCollaborativeTextContainer(
  root: Y.Map<unknown>,
  path: readonly string[],
  previous: Record<string, JsonValue>,
  next: Record<string, JsonValue>,
  edit?: CollaborativeTextEdit,
): Record<string, JsonValue> | null {
  const container = textContainerAt(root, path);
  if (!container) return null;
  return writeTextContainerMap(container.map, container.itemOf, previous, next, edit);
}

/** `writeCollaborativeTextContainer` of the container's own map. */
function writeTextContainerMap(
  map: Y.Map<unknown>,
  itemOf: string,
  previous: Record<string, JsonValue>,
  next: Record<string, JsonValue>,
  edit?: CollaborativeTextEdit,
): Record<string, JsonValue> | null {
  // The words and their formatting must be the ones typed in (the edit and
  // the formatting delta are measured from them); any other field is written
  // as a delta, as a publication writes it.
  if (!sameFormattedWords(yToJson(map) as Record<string, JsonValue>, previous)) return null;
  const text = map.get(COLLABORATIVE_TEXT_KEY);
  const exact = text instanceof Y.Text && edit && typeof next.text === "string" &&
    validTextEdit(edit, previous.text, next.text) ? new Map([[text, edit]]) : null;
  const outer = exactTextEdits;
  const outerRebase = rebaseStaleTextEdits;
  exactTextEdits = exact;
  rebaseStaleTextEdits = false;
  try {
    applyMapDelta(map, next, previous, itemOf);
  } finally {
    exactTextEdits = outer;
    rebaseStaleTextEdits = outerRebase;
  }
  return yToJson(map) as Record<string, JsonValue>;
}

/** The room's text container (a slide object or a table cell) at `path`, as
 * JSON, or null. */
export function collaborativeTextContainerAt(root: Y.Map<unknown>, path: readonly string[]): Record<string, JsonValue> | null {
  const container = textContainerAt(root, path);
  if (!container) return null;
  const value = yToJson(container.map);
  return isPlainObject(value) ? value : null;
}

/**
 * An edit typed into `base`, a text the room held, carried over the room's
 * changes of it since (`deltas`, oldest first: a collaborator's characters,
 * and this member's own keys written meanwhile): the range of the room's
 * text it now replaces, and the delta that turns the author's text after the
 * edit into the room's after it (for the editor to catch up, its caret moved
 * by it). The edit's insertion goes behind the character it was typed after,
 * before a collaborator's characters inserted at the same place (a caret
 * stays behind its owner's last letter, `mapIndexThroughTextDelta`); a
 * replaced range does not take in what a collaborator typed at its edges.
 * Null when a delta is not of the text it follows.
 */
export function carryTextEditThroughDeltas(
  base: string,
  edit: { start: number; end: number; insert: string },
  deltas: readonly (readonly CollaborativeTextDeltaOp[])[],
): { start: number; end: number; viewToRoom: CollaborativeTextDeltaOp[] } | null {
  if (edit.start < 0 || edit.start > edit.end || edit.end > base.length) return null;
  // Each character of the room's text by where it came from: the base's
  // index, or a collaborator's (negative, numbered).
  let tokens: number[] = Array.from({ length: base.length }, (_, index) => index);
  let chars: string[] = base.split("");
  let peer = 0;
  let start = edit.start;
  let end = edit.end;
  const collapsed = edit.start === edit.end;
  for (const delta of deltas) {
    const nextTokens: number[] = [];
    const nextChars: string[] = [];
    let at = 0;
    for (const op of delta) {
      if ("retain" in op) {
        if (at + op.retain > tokens.length) return null;
        for (let k = 0; k < op.retain; k += 1) { nextTokens.push(tokens[at]!); nextChars.push(chars[at]!); at += 1; }
      } else if ("insert" in op) {
        for (const char of op.insert.split("")) { peer += 1; nextTokens.push(-peer); nextChars.push(char); }
      } else {
        if (at + op.delete > tokens.length) return null;
        at += op.delete;
      }
    }
    for (; at < tokens.length; at += 1) { nextTokens.push(tokens[at]!); nextChars.push(chars[at]!); }
    start = mapIndexThroughTextDelta(start, delta, !collapsed);
    end = collapsed ? start : Math.max(start, mapIndexThroughTextDelta(end, delta, false));
    tokens = nextTokens;
    chars = nextChars;
  }
  // The author's text after the edit, and the room's, by the same tokens.
  const OWN = 1 << 30;
  const ownTokens = Array.from({ length: edit.insert.length }, (_, index) => OWN + index);
  const view = [
    ...Array.from({ length: edit.start }, (_, index) => index),
    ...ownTokens,
    ...Array.from({ length: base.length - edit.end }, (_, index) => edit.end + index),
  ];
  const room = [...tokens.slice(0, start), ...ownTokens, ...tokens.slice(end)];
  const roomChars = [...chars.slice(0, start), ...edit.insert.split(""), ...chars.slice(end)];
  const inView = new Set(view);
  const inRoom = new Set(room);
  const viewToRoom: CollaborativeTextDeltaOp[] = [];
  const push = (op: CollaborativeTextDeltaOp) => {
    const last = viewToRoom[viewToRoom.length - 1];
    if (last && "retain" in last && "retain" in op) last.retain += op.retain;
    else if (last && "delete" in last && "delete" in op) last.delete += op.delete;
    else if (last && "insert" in last && "insert" in op) last.insert += op.insert;
    else viewToRoom.push({ ...op });
  };
  let i = 0;
  let j = 0;
  while (i < view.length || j < room.length) {
    if (i < view.length && j < room.length && view[i] === room[j]) { push({ retain: 1 }); i += 1; j += 1; }
    else if (i < view.length && !inRoom.has(view[i]!)) { push({ delete: 1 }); i += 1; }
    else if (j < room.length && !inView.has(room[j]!)) { push({ insert: roomChars[j]! }); j += 1; }
    else return null;
  }
  const last = viewToRoom[viewToRoom.length - 1];
  if (last && "retain" in last) viewToRoom.pop();
  return { start, end, viewToRoom };
}

/** Whether two text containers (slide objects, table cells) hold the same
 * words formatted alike (`writeCollaborativeTextContainer`'s test). */
export function textContainersAlike(left: JsonValue | undefined, right: JsonValue | undefined): boolean {
  return isPlainObject(left) && isPlainObject(right) && sameFormattedWords(left, right);
}

/** The text container's own words and formatting fields. */
const TEXT_CONTAINER_WORD_KEYS = [COLLABORATIVE_TEXT_KEY, "runs", "paragraphs"] as const;

/**
 * `local` with its words and their formatting (`text`, `runs`,
 * `paragraphs`) taken from `room`, every other field as it is.
 */
export function withTextContainerWords(
  local: Record<string, JsonValue>,
  room: Record<string, JsonValue>,
): Record<string, JsonValue> {
  const out: Record<string, JsonValue> = { ...local };
  for (const key of TEXT_CONTAINER_WORD_KEYS) {
    if (hasJsonProperty(room, key) && room[key] !== undefined) out[key] = room[key]!;
    else delete out[key];
  }
  return out;
}

/** The value at a JSON `path` of a plain document (keyed list entries by id,
 * plain arrays by index), or undefined. */
export function jsonValueAt(doc: JsonValue | undefined, path: readonly string[]): JsonValue | undefined {
  let node: JsonValue | undefined = doc;
  for (const key of path) {
    if (Array.isArray(node)) {
      let index = node.findIndex((item) => isPlainObject(item) && item.id === key);
      if (index < 0 && /^(0|[1-9]\d*)$/.test(key) && !keyedListIds(node)) index = Number(key);
      node = index >= 0 ? node[index] : undefined;
    } else if (isPlainObject(node) && hasJsonProperty(node, key)) {
      node = node[key];
    } else {
      return undefined;
    }
  }
  return node;
}

/** A formatting's attributes per unit written back as the container's
 * `runs` or `paragraphs` (the JSON `decodeFormatting` reads from a text). */
function formattingJson(kind: FormatKind, text: string, units: readonly Attributes[], tail: Attributes | null): JsonValue {
  if (kind === "runs") {
    const runs: Array<{ text: string; style?: Attributes }> = [];
    for (let index = 0; index < text.length; index += 1) appendRun(runs, text[index]!, runStyleOf(units[index]));
    return runs as JsonValue;
  }
  type Paragraph = { text: string; runs: Array<{ text: string; style?: Attributes }>; attrs: Attributes | null };
  const paragraphs: Paragraph[] = [{ text: "", runs: [], attrs: null }];
  for (let index = 0; index < text.length; index += 1) {
    const current = paragraphs[paragraphs.length - 1]!;
    if (text[index] === "\n") {
      current.attrs = units[index] ?? {};
      paragraphs.push({ text: "", runs: [], attrs: null });
      continue;
    }
    current.text += text[index];
    appendRun(current.runs, text[index]!, runStyleOf(units[index]));
  }
  paragraphs[paragraphs.length - 1]!.attrs = tail ?? {};
  return paragraphs.map((paragraph) => {
    const out: Attributes = { text: paragraph.text };
    let hasRuns = false;
    for (const [key, value] of Object.entries(paragraph.attrs ?? {})) {
      if (!key.startsWith(PARAGRAPH_ATTRIBUTE)) continue;
      if (key === PARAGRAPH_RUNS_FLAG) hasRuns = value === true;
      else out[key.slice(PARAGRAPH_ATTRIBUTE.length)] = value;
    }
    if (hasRuns) out[RUNS_KEY] = paragraph.runs as JsonValue;
    return out;
  }) as JsonValue;
}

/**
 * The room's text container (`room`, as the room holds it) with this
 * member's edit of it written where the edit now stands in the room's words
 * (`at`: [start, end) of the room's text): the edit typed into the words
 * `previous` held (`edit`, of `previous.text`, giving `next`), while the
 * room's had moved on with a collaborator's characters. The typed characters
 * keep the formatting `next` gives them, the room's keep theirs; any other
 * field the edit changed is changed. Null when the formatting of the two is
 * not of one kind (the caller publishes the edit as before).
 */













function typedUnitsFollowingTheRoom(
  typed: Attributes[],
  insert: string,
  viewUnits: readonly Attributes[] | null,
  edit: { start: number; end: number },
  roomUnits: readonly Attributes[],
  at: { start: number; end: number },
): Attributes[] {
  if (!viewUnits || typed.length === 0) return typed;
  // The character the words were typed beside: the one before, or at the very
  // start the one after; the same character in the room (a key's insertion
  // goes right behind the character it was typed after, `carryTextEditThroughDeltas`).
  const viewNeighbour = edit.start > 0 ? viewUnits[edit.start - 1] : viewUnits[edit.end];
  const roomNeighbour = at.start > 0 ? roomUnits[at.start - 1] : roomUnits[at.end];
  if (!viewNeighbour || !roomNeighbour) return typed;
  const viewStyle = runStyleOf(viewNeighbour);
  const roomStyle = runStyleOf(roomNeighbour);
  if (jsonEquals(viewStyle as JsonValue, roomStyle as JsonValue)) return typed;
  return typed.map((unit, index) => {
    if (insert[index] === "\n") return unit;
    const own = runStyleOf(unit);
    // The neighbour's format as the room has it, and what the author set
    // apart from the neighbour on top of it, key by key.
    const style: Attributes = { ...roomStyle };
    for (const key of new Set([...Object.keys(own), ...Object.keys(viewStyle)])) {
      if (jsonEquals((own[key] ?? null) as JsonValue, (viewStyle[key] ?? null) as JsonValue)) continue;
      if (own[key] === undefined) delete style[key];
      else style[key] = own[key]!;
    }
    for (const [key, value] of Object.entries(unit)) if (key.startsWith(PARAGRAPH_ATTRIBUTE)) style[key] = value;
    return style;
  });
}

export function textContainerWithEditAt(
  room: Record<string, JsonValue>,
  previous: Record<string, JsonValue>,
  next: Record<string, JsonValue>,
  edit: CollaborativeTextEdit,
  at: { start: number; end: number },
): Record<string, JsonValue> | null {
  const roomText = room[COLLABORATIVE_TEXT_KEY];
  if (typeof roomText !== "string" || typeof next.text !== "string" || typeof previous.text !== "string") return null;
  if (!validTextEdit(edit, previous.text, next.text)) return null;
  if (at.start < 0 || at.start > at.end || at.end > roomText.length) return null;
  const text = roomText.slice(0, at.start) + edit.insert + roomText.slice(at.end);
  const out: Record<string, JsonValue> = { ...room };
  // Other fields the author changed with the key (a box growing with its words).
  for (const key of new Set([...Object.keys(previous), ...Object.keys(next)])) {
    if ((TEXT_CONTAINER_WORD_KEYS as readonly string[]).includes(key)) continue;
    const was = hasJsonProperty(previous, key) ? previous[key] : undefined;
    const is = hasJsonProperty(next, key) ? next[key] : undefined;
    if (was !== undefined && is !== undefined && jsonEquals(was, is)) continue;
    if (is === undefined) delete out[key];
    else out[key] = is;
  }
  out[COLLABORATIVE_TEXT_KEY] = text;
  const roomFormat = encodeFormatting(room);
  const nextFormat = encodeFormatting(next);
  const hasFormatting = (value: Record<string, JsonValue>) =>
    (hasJsonProperty(value, RUNS_KEY) && value[RUNS_KEY] !== undefined) ||
    (hasJsonProperty(value, PARAGRAPHS_KEY) && value[PARAGRAPHS_KEY] !== undefined);
  if (!roomFormat) {
    // Plain words on both sides: nothing but the text to write.
    if (!hasFormatting(room)) return hasFormatting(next) ? null : out;
    // The room's formatting is a value beside its words (rows holding a
    // line break, `encodeFormatting`): it is moved to spell the words with
    // the key in them, as every reader of the room moves it
    // (`alignValueFormatting`) -- the typed characters take the format of
    // the room's characters they were typed beside, the room's keep theirs.
    // Without this a key typed while a collaborator formatted such a label
    // could be written nowhere until the editor drew that format: it waited,
    // and the publication that merged it by comparing words lost letters
    
    // " ", "Q" and "W" gone; the label's first row holds a line break).
    const change = { start: at.start, end: at.end, insert: edit.insert };
    const paragraphs = room[PARAGRAPHS_KEY];
    if (Array.isArray(paragraphs) && paragraphs.length > 0) {
      const aligned = alignParagraphs(paragraphs, text, change);
      if (!aligned || !aligned.every((row) => isPlainObject(row) && typeof row.text === "string") ||
          (aligned as Array<{ text: string }>).map((row) => row.text).join("\n") !== text) return null;
      out[PARAGRAPHS_KEY] = aligned;
    }
    const runs = room[RUNS_KEY];
    if (Array.isArray(runs)) {
      const moved = spliceRuns(runs, roomText, change);
      if (!moved) return null;
      out[RUNS_KEY] = moved;
    }
    return out;
  }
  const previousFormat = encodeFormatting(previous);
  // The author's formatting is of another kind than the room's, or a value
  // (the editor has not drawn the room's yet): the typed characters take the
  // format of the room's character they were typed beside. A line break
  // typed so has no settings of a row to take: not carried.
  const sameKind = nextFormat !== null && nextFormat.kind === roomFormat.kind;
  if (!sameKind && (edit.insert.includes("\n") || !validTextEdit(edit, previous.text, next.text))) return null;
  const beside = at.start > 0 ? roomFormat.units[at.start - 1] : roomFormat.units[at.end];
  const typed = !sameKind
    ? Array.from({ length: edit.insert.length }, () => runStyleOf(beside))
    : typedUnitsFollowingTheRoom(
    nextFormat.units.slice(edit.start, edit.start + edit.insert.length),
    edit.insert,
    previousFormat?.kind === roomFormat.kind ? previousFormat.units : null,
    edit,
    roomFormat.units,
    at,
  );
  if (typed.length !== edit.insert.length) return null;
  const units = [...roomFormat.units.slice(0, at.start), ...typed, ...roomFormat.units.slice(at.end)];
  const tailChanged = sameKind && previousFormat?.kind === nextFormat.kind &&
    stableJson((previousFormat.tail ?? null) as JsonValue) !== stableJson((nextFormat.tail ?? null) as JsonValue);
  const tail = tailChanged ? nextFormat.tail : roomFormat.tail;
  const owned = ownedKey(roomFormat.kind);
  out[owned] = formattingJson(roomFormat.kind, text, units, tail);
  // Flat runs a paragraphs body also carries (as a value) spell the words too.
  if (roomFormat.kind === "paragraphs" && Array.isArray(room[RUNS_KEY])) {
    const moved = spliceRuns(room[RUNS_KEY] as JsonValue[], roomText, { start: at.start, end: at.end, insert: edit.insert });
    if (!moved) return null;
    out[RUNS_KEY] = moved;
  }
  return out;
}

/**
 * `doc` with the value at a JSON `path` (keyed list entries by id, plain
 * arrays by index, as the room's paths name them) replaced by `value`, the
 * objects along the path copied. `doc` itself when the path is not there.
 */
export function withJsonValueAt(doc: JsonValue, path: readonly string[], value: JsonValue): JsonValue {
  if (path.length === 0) return value;
  const [key, ...rest] = path;
  if (Array.isArray(doc)) {
    let index = doc.findIndex((item) => isPlainObject(item) && item.id === key);
    if (index < 0 && /^(0|[1-9]\d*)$/.test(key!) && !keyedListIds(doc)) index = Number(key);
    if (index < 0 || index >= doc.length) return doc;
    const child = withJsonValueAt(doc[index]!, rest, value);
    if (child === doc[index]) return doc;
    const out = doc.slice();
    out[index] = child;
    return out;
  }
  if (isPlainObject(doc) && hasJsonProperty(doc, key!)) {
    const child = withJsonValueAt(doc[key!]!, rest, value);
    return child === doc[key!] ? doc : { ...doc, [key!]: child };
  }
  return doc;
}

/**
 * A place in a room text that stays with its characters (a Yjs relative
 * position): `index` of the text as it stands now, bound to the character
 * before it (`assoc` < 0: a caret stays behind its owner's last letter when
 * a peer types at it) or after it.
 */
export function collaborativeTextAnchor(text: Y.Text, index: number, assoc: -1 | 0 = -1): Y.RelativePosition {
  return Y.createRelativePositionFromTypeIndex(text, Math.max(0, Math.min(index, text.length)), assoc);
}

/** Where `anchor` stands in `text` now, or null (another text's, or gone). */
export function resolveCollaborativeTextAnchor(text: Y.Text, anchor: Y.RelativePosition): number | null {
  if (!text.doc) return null;
  const at = Y.createAbsolutePositionFromRelativePosition(anchor, text.doc);
  return at && at.type === text ? at.index : null;
}

/** The edits `applyJsonDelta` writes exactly, by the room text they edit. */
let exactTextEdits: ReadonlyMap<Y.Text, CollaborativeTextEdit> | null = null;
/** Strict edits (`CollaborativeTextEdit.strict`) refused so far: a refused
 * text's formatting is not written either (it is measured from its words). */
let strictTextRefusals = 0;
/** A text `applyTextDelta` could not merge (`mergeText3` null), told to the writer. */
export interface AmbiguousTextWrite {
  /** The text as the room holds it (kept as it is). */
  readonly room: string;
  /** The text the writer has. */
  readonly mine: string;
  /** The text the writer changed it from. */
  readonly base: string;
}
/** What the writer does with a text it could not merge: "mine" writes the
 * writer's text whole over the room's (a merge into a scratch document that
 * becomes what this window shows: its own words stay whole); otherwise the
 * room's is kept. */
export type AmbiguousTextChoice = "mine" | void;
let ambiguousTextHandler: ((write: AmbiguousTextWrite) => AmbiguousTextChoice) | null = null;
/** The characters a comparison of strings must not delete; set for one `applyJsonDelta`. */
let undrawnTextItems: UndrawnTextItems | null = null;












export interface UndrawnTextItems {
  /** The room's state vector before characters of this text the editor may
   *  not have drawn arrived; null when it has drawn them all. */
  drawnTo(text: Y.Text): ReadonlyMap<number, number> | null;
  /** The editor's text was found to be the room's own. */
  drawn(text: Y.Text): void;
  /** A comparison would have deleted `count` such characters; they were kept. */
  kept(text: Y.Text, count: number): void;
}







const UNDRAWN_ALIGN_CELLS = 600_000;

/**
 * `spliceYText` for a publication of the editor's document. A room text that
 * holds collaborators' characters the editor may not have drawn
 * (`undrawnTextItems`) is not compared with the editor's as two strings --
 * that read an undrawn character missing from the editor's text as deleted,
 * and an editor's character equal to an undrawn one as the same character.
 * The two are aligned instead, a character the editor drew counting more
 * than an undrawn one: what the editor's text holds of the room's stays
 * (undrawn characters it already shows included, never written twice), a
 * drawn character it lacks is deleted, an undrawn one it lacks is kept, and
 * the editor's own characters are written where it typed them.
 */
function spliceYTextKeepingUndrawn(text: Y.Text, next: string): boolean {
  const guard = undrawnTextItems;
  const drawnTo = guard?.drawnTo(text) ?? null;
  if (!guard || !drawnTo) return spliceYText(text, next);
  const current = text.toString();
  if (current === next) {
    guard.drawn(text);
    return false;
  }
  const self = text.doc?.clientID;
  // Each character of the room's text: drawn or not, by its id.
  const undrawn = new Uint8Array(current.length);
  let undrawnCount = 0;
  let index = 0;
  for (let item = text._start; item; item = item.right) {
    if (item.deleted || !item.countable) continue;
    if (item.id.client !== self) {
      const firstUndrawn = Math.max(0, (drawnTo.get(item.id.client) ?? 0) - item.id.clock);
      for (let at = firstUndrawn; at < item.length; at += 1) {
        undrawn[index + at] = 1;
        undrawnCount += 1;
      }
    }
    index += item.length;
  }
  const plain = textSplice(current, next);
  const writeTarget = plain.start;
  // Nothing undrawn, or nothing deleted: the comparison takes no one's characters.
  if (undrawnCount === 0 || plain.end <= plain.start) return spliceYText(text, next);
  // The window to align: equal ends of drawn characters only (an undrawn
  // character equal to the editor's is not taken as the editor's own).
  let head = 0;
  while (head < current.length && head < next.length && undrawn[head] === 0 && current[head] === next[head]) head += 1;
  let tail = 0;
  while (tail < current.length - head && tail < next.length - head &&
    undrawn[current.length - 1 - tail] === 0 && current[current.length - 1 - tail] === next[next.length - 1 - tail]) tail += 1;
  const roomEnd = current.length - tail;
  const nextEnd = next.length - tail;
  const n = roomEnd - head;
  const m = nextEnd - head;
  type Step = { keep: number } | { remove: number } | { write: string };
  const steps: Step[] = [];
  let kept = 0;
  if (n * m <= UNDRAWN_ALIGN_CELLS) {
    // Weighted longest common subsequence: a drawn character 2, an undrawn 1.
    const width = m + 1;
    const score = new Int32Array((n + 1) * width);
    for (let i = n - 1; i >= 0; i -= 1) {
      const room = current.charCodeAt(head + i);
      const weight = undrawn[head + i] === 1 ? 1 : 2;
      for (let j = m - 1; j >= 0; j -= 1) {
        let best = Math.max(score[(i + 1) * width + j]!, score[i * width + j + 1]!);
        if (room === next.charCodeAt(head + j)) best = Math.max(best, weight + score[(i + 1) * width + j + 1]!);
        score[i * width + j] = best;
      }
    }
    const push = (step: Step) => {
      const last = steps[steps.length - 1];
      if (last && "keep" in last && "keep" in step) last.keep += step.keep;
      else if (last && "remove" in last && "remove" in step) last.remove += step.remove;
      else if (last && "write" in last && "write" in step) last.write += step.write;
      else steps.push(step);
    };
    let i = 0;
    let j = 0;
    while (i < n || j < m) {
      const here = score[i * width + j]!;
      if (i < n && j < m && current.charCodeAt(head + i) === next.charCodeAt(head + j) &&
          here === (undrawn[head + i] === 1 ? 1 : 2) + score[(i + 1) * width + j + 1]!) {
        push({ keep: 1 });
        i += 1;
        j += 1;
      } else if (i < n && undrawn[head + i] === 1 && here === score[(i + 1) * width + j]!) {
        // A collaborator's character the editor has not drawn stays where
        // they put it; the editor's own characters land after it, where its
        // own (deleted or kept) ones stand.
        kept += 1;
        push({ keep: 1 });
        i += 1;
      } else if (j < m && (i >= n || here === score[i * width + j + 1]!)) {
        // The editor's own character, before a drawn one of the room's it deleted.
        push({ write: next[head + j]! });
        j += 1;
      } else {
        if (undrawn[head + i] === 1) {
          kept += 1;
          push({ keep: 1 });
        } else {
          push({ remove: 1 });
        }
        i += 1;
      }
    }
  } else {
    // Too long to align: the drawn characters of the compared range go, the
    // undrawn stay where they stand, the editor's change is written before them.
    let from = plain.start;
    for (let at = plain.start; at <= plain.end; at += 1) {
      if (at < plain.end && undrawn[at] === 0) continue;
      if (at > from) steps.push({ remove: at - from });
      if (at < plain.end) {
        kept += 1;
        steps.push({ keep: 1 });
      }
      from = at + 1;
    }
    if (plain.insert) steps.unshift({ write: plain.insert });
    steps.unshift({ keep: plain.start - head });
  }
  if (kept === 0) return spliceYText(text, next);
  guard.kept(text, kept);
  let at = head;
  let touched = false;
  for (const step of steps) {
    if ("keep" in step) at += step.keep;
    else if ("remove" in step) {
      text.delete(at, step.remove);
      touched = true;
    } else {
      // The editor's letters stand at `plain.start` of `next`.
      insertFormatted(text, at, step.write, writeTarget);
      at += step.write.length;
      touched = true;
    }
  }
  return touched;
}
/** Whether an exact edit typed on a text the base had moved past is rebased
 *  onto the room (`staleEditBase`); set for one `applyJsonDelta`. */
let rebaseStaleTextEdits = false;

function scalarEquals(a: unknown, b: unknown): boolean {
  return a === b || (Number.isNaN(a) && Number.isNaN(b));
}

/** Deep-equality for the JSON subset — used to skip unchanged writes. */
export function jsonEquals(a: JsonValue, b: JsonValue): boolean {
  if (scalarEquals(a, b)) return true;
  if (Array.isArray(a) && Array.isArray(b)) {
    return (
      a.length === b.length && a.every((item, i) => jsonEquals(item, b[i]))
    );
  }
  if (isPlainObject(a) && isPlainObject(b)) {
    const aKeys = Object.keys(a).filter((key) => hasJsonProperty(a, key));
    const bKeys = Object.keys(b).filter((key) => hasJsonProperty(b, key));
    if (aKeys.length !== bKeys.length) return false;
    return aKeys.every(
      (key) =>
        hasJsonProperty(b, key) && jsonEquals(a[key], (b as Record<string, JsonValue>)[key]),
    );
  }
  return false;
}

/**
 * `field` is the key `value` is stored under; `itemOf` names the keyed list
 * `value` is an entry of (it decides which child keys are collaborative text).
 */
function toYValue(value: JsonValue, field?: string, itemOf?: string): unknown {
  // An EMPTY array becomes a list-map too, not a plain Y.Array.
  //
  // The representation must not flip between empty and non-empty. While a
  // list was a plain array, two members adding their FIRST item concurrently
  // each replaced the whole array, and one of them lost their work — on a
  // fresh PDF, that is the first annotation two people draw. `isKeyedList`
  // has always documented this hazard and deferred to a `preferKeyed` the
  // caller was supposed to supply; no such thing was ever implemented, so
  
  //
  // Seeding it as a list-map costs nothing: `yToJson` reads an empty one back
  // as `[]`, and a key that turns out to hold a NON-keyed array is replaced
  // wholesale on its first real value, exactly as before.
  const listIds = keyedListIds(value, field);
  if (listIds || (Array.isArray(value) && value.length === 0)) {
    const list = new Y.Map<unknown>();
    list.set(LIST_MARKER, true);
    const order = new Y.Array<string>();
    order.push(listIds ?? []);
    list.set(LIST_ORDER, order);
    const items = new Y.Map<unknown>();
    for (const [index, item] of (
      value as Record<string, JsonValue>[]
    ).entries()) {
      const id = listIds?.[index];
      if (!id) continue;
      items.set(id, toYValue(item, undefined, field));
      if (holdsAbsentText(item, field)) list.set(ABSENT_TEXT_FLAG + id, true);
    }
    list.set(LIST_ITEMS, items);
    return list;
  }
  if (Array.isArray(value)) {
    const arr = new Y.Array<unknown>();
    const entryOf = arrayEntryContext(itemOf);
    arr.push(value.map((item) => toYValue(item, undefined, entryOf)));
    return arr;
  }
  if (isPlainObject(value)) {
    const map = new Y.Map<unknown>();
    const formatting = itemOf !== undefined && COLLABORATIVE_TEXT_LISTS.has(itemOf) ? encodeFormatting(value) : null;
    for (const [key, entry] of Object.entries(value)) {
      if (entry === undefined) continue;
      if (formatting && key === ownedKey(formatting.kind)) continue;
      if (formatting && key === COLLABORATIVE_TEXT_KEY) {
        // The words with their formatting (collaborative formatting).
        const text = new Y.Text();
        const words = entry as string;
        const keys = formatting.units.map((attrs) => stableJson(attrs));
        let at = 0;
        while (at < words.length) {
          let end = at + 1;
          while (end < words.length && keys[end] === keys[at]) end += 1;
          text.insert(at, words.slice(at, end), { ...(formatting.units[at] ?? {}) });
          at = end;
        }
        map.set(key, text);
        continue;
      }
      map.set(key, typeof entry === "string" && isCollaborativeTextField(key, itemOf)
        ? new Y.Text(entry)
        : toYValue(entry, key, childArrayContext(key, itemOf)));
    }
    if (formatting) {
      map.set(FORMAT_MARKER, formatting.kind);
      if (formatting.tail) map.set(FORMAT_TAIL, new Y.Map<unknown>(Object.entries(formatting.tail)));
    }
    // A shape's label exists, empty, from the shape's creation on (TRIAGE 51).
    if (holdsAbsentText(value, itemOf) && value[COLLABORATIVE_TEXT_KEY] === undefined) map.set(COLLABORATIVE_TEXT_KEY, new Y.Text());
    return map;
  }
  return value;
}

function isListMap(value: unknown): value is Y.Map<unknown> {
  return value instanceof Y.Map && value.get(LIST_MARKER) === true;
}

/** Read a Yjs subtree back as plain JSON. */
export function yToJson(value: unknown): JsonValue {
  return readYJson(value, yToJson);
}

/** `runs` with `text` of theirs replaced as the splice says; a typed word takes
 * the style of the run it follows. Null when they do not partition that text. */
function spliceRuns(runs: JsonValue[], before: string, { start, end, insert }: TextSplice): JsonValue[] | null {
  if (!runs.every((run) => isPlainObject(run) && typeof run.text === "string")) return null;
  if ((runs as Array<{ text: string }>).map((run) => run.text).join("") !== before) return null;
  const out: JsonValue[] = [];
  let at = 0;
  let inserted = false;
  for (const run of runs as Array<Record<string, JsonValue> & { text: string }>) {
    const from = at;
    at += run.text.length;
    let words = run.text.slice(0, Math.max(0, start - from));
    if (!inserted && start <= at) {
      words += insert;
      inserted = true;
    }
    words += run.text.slice(Math.max(0, end - from));
    if (words.length > 0) out.push({ ...run, text: words });
  }
  if (!inserted && insert.length > 0) out.push({ text: insert });
  return out;
}

/** The paragraphs of a text they no longer spell, moved to spell it: only those
 * the change touches, keeping their settings and the words' styles. */
function alignParagraphs(paragraphs: JsonValue[], text: string, known?: TextSplice): JsonValue[] | null {
  if (!paragraphs.every((paragraph) => isPlainObject(paragraph) && typeof paragraph.text === "string")) return null;
  const list = paragraphs as Array<Record<string, JsonValue> & { text: string }>;
  const joined = list.map((paragraph) => paragraph.text).join("\n");
  if (joined === text) return null;
  // The change where it was made, when the caller knows it (a key carried
  // into these words); else the one change between the two texts.
  const change = known && joined.slice(0, known.start) + known.insert + joined.slice(known.end) === text
    ? known : textSplice(joined, text);
  let first = -1;
  let last = list.length - 1;
  let firstAt = 0;
  let lastAt = 0;
  let at = 0;
  for (let index = 0; index < list.length; index += 1) {
    const ends = at + list[index]!.text.length;
    if (first < 0 && change.start <= ends) {
      first = index;
      firstAt = at;
    }
    if (first >= 0 && change.end <= ends) {
      last = index;
      lastAt = at;
      break;
    }
    at = ends + 1;
  }
  const touched = list.slice(first, last + 1);
  const words = touched.map((paragraph) => paragraph.text).join("\n");
  const local = { start: change.start - firstAt, end: change.end - firstAt, insert: change.insert };
  const merged: Record<string, JsonValue> = {
    ...touched[0]!,
    text: list[first]!.text.slice(0, change.start - firstAt) + change.insert + list[last]!.text.slice(change.end - lastAt),
  };
  delete merged.runs;
  if (touched.every((paragraph) => Array.isArray(paragraph.runs))) {
    const runs = touched.flatMap((paragraph, index) => {
      const own = paragraph.runs as JsonValue[];
      if (index === touched.length - 1) return own;
      const style = isPlainObject(own[own.length - 1]) ? (own[own.length - 1] as Record<string, JsonValue>).style : undefined;
      return [...own, style === undefined ? { text: "\n" } : { text: "\n", style }];
    });
    const moved = spliceRuns(runs, words, local);
    if (moved) merged.runs = moved;
  }
  return [...list.slice(0, first), merged, ...list.slice(last + 1)];
}











function alignValueFormatting(block: Record<string, JsonValue>): void {
  const text = block.text;
  if (typeof text !== "string") return;
  const paragraphs = block[PARAGRAPHS_KEY];
  if (Array.isArray(paragraphs) && paragraphs.length > 0) {
    const aligned = alignParagraphs(paragraphs, text);
    if (aligned) block[PARAGRAPHS_KEY] = aligned;
  }
  const runs = block[RUNS_KEY];
  if (Array.isArray(runs) && runs.every((run) => isPlainObject(run) && typeof run.text === "string")) {
    const before = (runs as Array<{ text: string }>).map((run) => run.text).join("");
    if (before !== text) {
      const moved = spliceRuns(runs, before, textSplice(before, text));
      if (moved) block[RUNS_KEY] = moved;
    }
  }
}

function readYJson(value: unknown, child: (value: unknown) => JsonValue): JsonValue {
  if (isListMap(value)) {
    const order = value.get(LIST_ORDER);
    const items = value.get(LIST_ITEMS);
    if (!(order instanceof Y.Array) || !(items instanceof Y.Map)) return [];
    const out: JsonValue[] = [];
    const seen = new Set<string>();
    for (const id of order.toArray() as string[]) {
      if (seen.has(id)) continue;
      seen.add(id);
      if (items.has(id)) out.push(withAbsentTextHidden(value, id, items.get(id), child(items.get(id))));
    }
    // Entries added concurrently by a peer whose order write lost the race
    // must still appear — appended rather than dropped.
    for (const id of items.keys()) {
      if (!seen.has(id)) out.push(withAbsentTextHidden(value, id, items.get(id), child(items.get(id))));
    }
    return out;
  }
  if (value instanceof Y.Map) {
    const out: Record<string, JsonValue> = {};
    const kind = formatKindOf(value);
    for (const [key, entry] of value.entries()) {
      if (key === FORMAT_MARKER || key === FORMAT_TAIL) continue;
      out[key] = child(entry);
    }
    // A block whose formatting is its text's reads it back from there;
    // formatting a writer of the older model set as a value is read as written.
    const text = value.get(COLLABORATIVE_TEXT_KEY);
    if (kind && !value.has(ownedKey(kind)) && text instanceof Y.Text) {
      out[ownedKey(kind)] = decodeFormatting(kind, text, value.get(FORMAT_TAIL));
    }
    if (text instanceof Y.Text) alignValueFormatting(out);
    return out;
  }
  if (value instanceof Y.Array) {
    return value.toArray().map((entry) => child(entry));
  }
  if (value instanceof Y.Text) return value.toString();
  return (value ?? null) as JsonValue;
}

/**
 * Each shared type's JSON as last read, until a transaction changes it or
 * anything below it. Reading a whole page document is then the cost of the
 * path an edit changed, not of the document: a keystroke in one text box of
 * a 24-slide deck read every slide again, several times per key.
 */
const sharedJsonOf = new WeakMap<Y.AbstractType<unknown>, JsonValue>();
const sharedJsonDocs = new WeakSet<Y.Doc>();
/** Every object a shared read returned (see {@link isSharedJsonRead}). */
const sharedJsonReads = new WeakSet<object>();

/**
 * Whether `value` is an object {@link yToJsonShared} returned. A shared read
 * is read-only (the next read of an unchanged subtree is the same object), so
 * what is derived from it -- its canonical text, a copy taken to freeze it --
 * stands for as long as the object does, exactly as for a frozen object.
 */
export function isSharedJsonRead(value: unknown): boolean {
  return value !== null && typeof value === "object" && sharedJsonReads.has(value);
}











function forgetPendingSharedJson(doc: Y.Doc): void {
  const pending = doc._transactionCleanups;
  if (pending.length === 0) return;
  for (const transaction of pending) {
    for (const type of transaction.changed.keys()) {
      for (
        let current: Y.AbstractType<unknown> | null = type as unknown as Y.AbstractType<unknown>;
        current;
        current = (current._item?.parent as Y.AbstractType<unknown> | undefined) ?? null
      ) {
        sharedJsonOf.delete(current);
      }
    }
  }
}

function followSharedJson(doc: Y.Doc): void {
  if (sharedJsonDocs.has(doc)) return;
  sharedJsonDocs.add(doc);
  // Before the transaction's observers run: they read the document.
  doc.on("beforeObserverCalls", (transaction: Y.Transaction) => {
    for (const type of transaction.changed.keys()) {
      for (
        let current: Y.AbstractType<unknown> | null = type as unknown as Y.AbstractType<unknown>;
        current;
        current = (current._item?.parent as Y.AbstractType<unknown> | undefined) ?? null
      ) {
        sharedJsonOf.delete(current);
      }
    }
  });
}

/**
 * {@link yToJson}, sharing every unchanged subtree with the previous read of
 * the same document: two reads with no change between them are the same
 * object, and after an edit only the changed path is new. The result is
 * READ-ONLY -- a caller that mutates it corrupts the next read.
 */
export function yToJsonShared(value: unknown): JsonValue {
  if (!(value instanceof Y.AbstractType) || !value.doc) return readYJson(value, yToJsonShared);
  followSharedJson(value.doc);
  forgetPendingSharedJson(value.doc);
  const cached = sharedJsonOf.get(value);
  if (cached !== undefined) return cached;
  const json = readYJson(value, yToJsonShared);
  // Under test a caller that writes into a shared read fails loudly.
  if (json !== null && typeof json === "object") {
    if (process.env.NODE_ENV === "test") Object.freeze(json);
    sharedJsonReads.add(json);
  }
  sharedJsonOf.set(value, json);
  return json;
}

/** Session-local history over the actual shared tree. Remote transactions and
 * initial hydration must use a different origin from the caller's local edits.
 * Replaying the Yjs operation keeps peer changes instead of replacing their
 * current document with an older editor snapshot. */
export function createJsonCollaborationHistory(
  root: Y.Map<unknown>,
  options: {
    localOrigin: object | symbol;
    canWrite: () => boolean;
    /** Apply technical updates normally, without treating them as user input
     * or as peer edits that protect creations/order or split a capture. */
    maintenanceOrigins?: ReadonlySet<unknown>;
  },
) {
  // Y.Text counts as a container: a peer typing into a text this member
  // created (or upgraded from a legacy scalar) must keep that text alive when
  // the creation is undone, exactly like a peer-edited object.
  type Container = Y.Map<unknown> | Y.Array<unknown> | Y.Text;
  type StackItem = Y.UndoManager["undoStack"][number];
  const doc = root.doc;
  if (!doc) throw new Error("JSON history requires an attached collaboration document.");
  const maintenanceOrigins = new Set(options.maintenanceOrigins);
  if (maintenanceOrigins.has(options.localOrigin)) throw new Error("Maintenance origin cannot also be the local author origin.");
  const peerTouched = new WeakSet<Container>();
  const listeners = new Set<() => void>();
  const peerOrderRevision = new WeakMap<Y.Array<unknown>, number>();
  const orderRevisions = new WeakMap<StackItem, Map<Y.Array<unknown>, number>>();
  let replaying: { stack: StackItem[]; entries: StackItem[] } | null = null;
  const isContainer = (value: unknown): value is Container =>
    value instanceof Y.Map || value instanceof Y.Array || value instanceof Y.Text;
  const isListOrder = (value: unknown): value is Y.Array<unknown> => {
    if (!(value instanceof Y.Array)) return false;
    const list = value._item?.parent;
    return isListMap(list) && list.get(LIST_ORDER) === value;
  };
  const isPreservedCreation = (type: Container, entry: StackItem): boolean =>
    Boolean(type._item && peerTouched.has(type) && Y.isDeleted(entry.insertions, type._item.id));
  const preserveCreation = (type: Container): boolean => {
    // UndoManager may skip an obsolete stack item and pop the next one in the
    // same transaction. Its remaining stack length identifies the current item.
    const entry = replaying?.entries[replaying.stack.length];
    return Boolean(entry && isPreservedCreation(type, entry));
  };
  const manager = new Y.UndoManager(root, {
    trackedOrigins: new Set([options.localOrigin]),
    captureTransaction: (transaction) => !maintenanceOrigins.has(transaction.origin),
    captureTimeout: 500,
    deleteFilter(item) {
      // Undoing creation must not delete a container now used by a peer, nor
      // strip its original attributes one by one while retaining peer fields.
      if (item.content.getContent().some((value) => isContainer(value) && preserveCreation(value))) return false;
      let parent: unknown = item.parent;
      while (isContainer(parent)) {
        if (preserveCreation(parent)) return false;
        parent = parent._item?.parent;
      }
      // Preserve the position of that retained object as well as its contents.
      if (item.parent instanceof Y.Array) {
        const list = item.parent._item?.parent;
        if (isListMap(list) && list.get(LIST_ORDER) === item.parent) {
          const items = list.get(LIST_ITEMS);
          if (items instanceof Y.Map && item.content.getContent().some((id) => {
            const value = typeof id === "string" ? items.get(id) : null;
            return isContainer(value) && preserveCreation(value);
          })) return false;
        }
      }
      return true;
    },
  });
  const captureOrderRevisions = ({ stackItem, changedParentTypes }: {
    stackItem: StackItem;
    changedParentTypes: Y.Transaction["changedParentTypes"];
  }) => {
    const revisions = orderRevisions.get(stackItem) ?? new Map<Y.Array<unknown>, number>();
    for (const type of changedParentTypes.keys()) {
      if (isListOrder(type)) revisions.set(type, peerOrderRevision.get(type) ?? 0);
    }
    orderRevisions.set(stackItem, revisions);
  };
  manager.on("stack-item-added", captureOrderRevisions);
  manager.on("stack-item-updated", captureOrderRevisions);
  const observePeer = (transaction: Y.Transaction) => {
    if (transaction.origin === options.localOrigin || transaction.origin === manager ||
        maintenanceOrigins.has(transaction.origin)) return;
    // Do not merge local history across an intervening peer edit. Otherwise
    // one capture interval could treat a peer's new order as our own baseline.
    for (const type of transaction.changedParentTypes.keys()) {
      if (isContainer(type)) {
        peerTouched.add(type);
        if (type === root) manager.stopCapturing();
      }
      if (isListOrder(type)) peerOrderRevision.set(type, (peerOrderRevision.get(type) ?? 0) + 1);
    }
  };
  doc.on("afterTransaction", observePeer);
  let disposed = false;
  let historyMutationDepth = 0;
  const mutateHistory = <T>(operation: () => T): T => {
    historyMutationDepth++;
    try { return operation(); } finally { historyMutationDepth--; }
  };
  const replay = (direction: "undo" | "redo"): Record<string, JsonValue> | null => mutateHistory(() => {
    if (disposed || !options.canWrite()) return null;
    manager.stopCapturing();
    const stack = direction === "undo" ? manager.undoStack : manager.redoStack;
    // List order is one shared property: its Y.Array stores a full ordering,
    // so native array undo would resurrect old positions ahead of a peer's
    // replacement. Exclude only conflicting order structs from replay; object
    // maps still undo by identity. A restored object missing from the newer
    // order is appended by yToJson, preserving every peer's relative position.
    // The same applies when creation is retained for a peer: its order change
    // must not create a phantom undo step or remove that retained object.
    doc.transact((transaction) => {
      for (const entry of stack) {
        const protectedOrders = new Set<Y.Array<unknown>>();
        for (const [order, revision] of orderRevisions.get(entry) ?? []) {
          const list = order._item?.parent;
          const items = isListMap(list) ? list.get(LIST_ITEMS) : null;
          if ((peerOrderRevision.get(order) ?? 0) !== revision ||
            (items instanceof Y.Map && Array.from(items.values()).some((value) =>
              isContainer(value) && isPreservedCreation(value, entry)))) {
            protectedOrders.add(order);
          }
        }
        if (protectedOrders.size === 0) continue;
        for (const field of ["insertions", "deletions"] as const) {
          const filtered = Y.createDeleteSet();
          Y.iterateDeletedStructs(transaction, entry[field], (item) => {
            if (item instanceof Y.Item && protectedOrders.has(item.parent as Y.Array<unknown>)) return;
            const ranges = filtered.clients.get(item.id.client) ?? [];
            ranges.push({ clock: item.id.clock, len: item.length });
            filtered.clients.set(item.id.client, ranges);
          });
          entry[field] = filtered;
        }
      }
    }, manager);
    replaying = { stack, entries: stack.slice() };
    try {
      if (!manager[direction]()) {
        // Obsolete/conflicting entries can be consumed without a Yjs popped
        // event. Subscribers still need to disable the now-empty action.
        if (stack.length !== replaying.entries.length) listeners.forEach((listener) => listener());
        return null;
      }
      return yToJson(root) as Record<string, JsonValue>;
    } finally { replaying = null; }
  });
  const replayStep = (direction: "undo" | "redo", token: unknown): Record<string, JsonValue> | null => mutateHistory(() => {
    if (disposed || replaying || !options.canWrite()) return null;
    const stack = direction === "undo" ? manager.undoStack : manager.redoStack;
    if (!token || stack.at(-1) !== token) return null;
    // A workbook action may span multiple Y.Docs. Each shard must consume
    // only its part of that action: Yjs otherwise skips an obsolete entry
    // and can undo an older, unrelated action on this shard in the same call.
    const older = stack.splice(0, stack.length - 1);
    const opposite = direction === "undo" ? manager.redoStack : manager.undoStack;
    // Yjs also consults both stacks to distinguish earlier local deletions
    // from peer map changes. Keep that causal information visible while only
    // the selected source entry can be popped.
    opposite.unshift(...older);
    try {
      return replay(direction);
    } finally {
      opposite.splice(0, older.length);
      stack.unshift(...older);
      // Native stack notifications ran while older entries were fenced off.
      // Publish the restored availability even when this step was obsolete.
      listeners.forEach((listener) => listener());
    }
  });
  const discardStep = (direction: "undo" | "redo", token: unknown): boolean => {
    if (disposed || historyMutationDepth > 0) return false;
    const stack = direction === "undo" ? manager.undoStack : manager.redoStack;
    const index = stack.findIndex((entry) => entry === token);
    if (index < 0) return false;
    return mutateHistory(() => {
      manager.stopCapturing();
      const [entry] = stack.splice(index, 1);
      orderRevisions.delete(entry);
      // Bookkeeping only. UndoManager.clear() changes document retention and
      // would release items that another remaining entry may still need.
      // Keep those flags conservative until the document/history is retired.
      listeners.forEach((listener) => listener());
      return true;
    });
  };
  return {
    get canUndo() { return !disposed && options.canWrite() && manager.undoStack.length > 0; },
    get canRedo() { return !disposed && options.canWrite() && manager.redoStack.length > 0; },
    /** How many steps of this member's each stack holds (a history across
     * rooms counts them: lib/collab/multi-room-history). */
    get undoDepth() { return disposed ? 0 : manager.undoStack.length; },
    get redoDepth() { return disposed ? 0 : manager.redoStack.length; },
    undo: () => replay("undo"),
    redo: () => replay("redo"),
    get undoToken(): unknown { return disposed ? null : manager.undoStack.at(-1) ?? null; },
    get redoToken(): unknown { return disposed ? null : manager.redoStack.at(-1) ?? null; },
    undoStep: (token: unknown) => replayStep("undo", token),
    redoStep: (token: unknown) => replayStep("redo", token),
    /** Remove this exact stack-entry identity, including below the top. No
     * inverse is applied. Allowed while read-only; false for absent/retired
     * tokens or during history replay/notification. */
    discardStep,
    stopCapturing: () => { if (!disposed) manager.stopCapturing(); },
    /** The next local change joins the last undo step, as Yjs joins changes
     * made within its capture interval: a correction worked out from that
     * step at once (a table's rows fitted to the words just typed) is undone
     * and redone with it, not on its own. */
    continueLastStep: () => {
      if (!disposed && manager.undoStack.length > 0) manager.lastChange = Date.now();
    },
    subscribe(listener: () => void) {
      if (disposed) return () => {};
      listeners.add(listener);
      manager.on("stack-item-added", listener);
      manager.on("stack-item-popped", listener);
      manager.on("stack-cleared", listener);
      return () => {
        listeners.delete(listener);
        manager.off("stack-item-added", listener);
        manager.off("stack-item-popped", listener);
        manager.off("stack-cleared", listener);
      };
    },
    destroy() {
      if (disposed) return;
      disposed = true;
      listeners.clear();
      doc.off("afterTransaction", observePeer);
      manager.destroy();
    },
  };
}

/** Keep local history when a shard's network session is retired. The replica
 * receives real Yjs updates, preserving client/item identities and tombstones;
 * a JSON mirror would lose peer ABA changes and deleted values during reload. */
export function createJsonCollaborationHistoryReplica(options: {
  rootKey: string;
  scopeKey: string;
  localOrigin: object | symbol;
  replayOrigin: object | symbol;
  canWrite: () => boolean;
  maintenanceOrigins?: ReadonlySet<unknown>;
}) {
  const maintenanceOrigins = new Set(options.maintenanceOrigins);
  if (maintenanceOrigins.has(options.localOrigin) || maintenanceOrigins.has(options.replayOrigin)) {
    throw new Error("Maintenance origins cannot also be author or history replay origins.");
  }
  const replica = new Y.Doc();
  const root = replica.getMap<unknown>(options.rootKey);
  const remoteOrigin = Symbol("history-replica-remote");
  let disposed = false;
  let binding: { doc: Y.Doc; detach: () => void } | null = null;
  const writable = () => !disposed && binding !== null &&
    !binding.doc.isDestroyed && options.canWrite();
  const history = createJsonCollaborationHistory(root, {
    localOrigin: options.localOrigin,
    canWrite: writable,
    maintenanceOrigins,
  });
  const replay = (direction: "undo" | "redo", token?: unknown) => {
    if (!writable() || !binding) return null;
    const current = binding;
    // Catch up even if the network doc was replaced between user actions.
    Y.applyUpdate(replica, Y.encodeStateAsUpdate(current.doc), remoteOrigin);
    const result = token === undefined
      ? history[direction]()
      : direction === "undo" ? history.undoStep(token) : history.redoStep(token);
    if (!result) return null;
    // Include any missing dependencies retained for history, not an old JSON
    // snapshot. Live peer structs already present in the target are untouched.
    const update = Y.encodeStateAsUpdate(replica, Y.encodeStateVector(current.doc));
    Y.applyUpdate(current.doc, update, options.replayOrigin);
    return yToJson(current.doc.getMap(options.rootKey)) as Record<string, JsonValue>;
  };
  return {
    get canUndo() { return history.canUndo; },
    get canRedo() { return history.canRedo; },
    get undoToken() { return history.undoToken; },
    get redoToken() { return history.redoToken; },
    undo: () => replay("undo"),
    redo: () => replay("redo"),
    undoStep: (token: unknown) => replay("undo", token),
    redoStep: (token: unknown) => replay("redo", token),
    // No catch-up or live-document transaction: detached replicas can prune
    // a retired compound token while retaining their older usable history.
    discardStep: history.discardStep,
    stopCapturing: history.stopCapturing,
    subscribe: history.subscribe,
    bind(doc: Y.Doc, scopeKey: string): (() => void) | null {
      if (disposed || doc.isDestroyed || scopeKey !== options.scopeKey) return null;
      binding?.detach();
      Y.applyUpdate(replica, Y.encodeStateAsUpdate(doc), remoteOrigin);
      const current = { doc, detach: () => {} };
      const receive = (update: Uint8Array, origin: unknown) => {
        if (binding !== current || origin === options.replayOrigin) return;
        // Keep maintenance structs/tombstones in the replica, with their
        // classification intact. Ignoring the bytes would later make the
        // catch-up import mistake them for a new peer change.
        Y.applyUpdate(replica, update,
          origin === options.localOrigin || maintenanceOrigins.has(origin) ? origin : remoteOrigin);
      };
      current.detach = () => {
        doc.off("update", receive);
        if (binding === current) binding = null;
      };
      binding = current;
      doc.on("update", receive);
      return current.detach;
    },
    destroy() {
      if (disposed) return;
      disposed = true;
      binding?.detach();
      history.destroy();
      replica.destroy();
    },
  };
}

/**
 * Write `next` into `target`, touching only what actually changed. Must run
 * inside a transaction (the caller owns the origin tag).
 */
export function applyJsonToYMap(
  target: Y.Map<unknown>,
  next: Record<string, JsonValue>,
  /** Keys of `target` that are not this writer's: left as they are when
   * `next` does not state them (a document attribute a newer build wrote). */
  keep?: (key: string) => boolean,
): void {
  for (const key of Array.from(target.keys())) {
    if (!hasJsonProperty(next, key) && !keep?.(key)) target.delete(key);
  }
  for (const [key, value] of Object.entries(next)) {
    if (value !== undefined) applyJsonEntry(target, key, value);
  }
}

/**
 * `itemOf`: `value` is an entry of the keyed list of that name.
 * `parentItemOf`: `parent` itself is such an entry (decides whether `key` is
 * a collaborative text field).
 */
function applyJsonEntry(
  parent: Y.Map<unknown>,
  key: string,
  value: JsonValue,
  itemOf?: string,
  parentItemOf?: string,
): void {
  const current = parent.get(key);
  const nextIds = keyedListIds(value, key);

  if (nextIds) {
    if (!isListMap(current)) {
      parent.set(key, toYValue(value, key, itemOf));
      return;
    }
    const order = current.get(LIST_ORDER) as Y.Array<string>;
    const items = current.get(LIST_ITEMS) as Y.Map<unknown>;
    for (const id of Array.from(items.keys())) {
      if (!nextIds.includes(id)) items.delete(id);
    }
    for (const [index, item] of (value as JsonValue[]).entries()) {
      applyJsonEntry(items, nextIds[index] as string, item, key);
    }
    const currentIds = order.toArray();
    if (
      currentIds.length !== nextIds.length ||
      currentIds.some((id, index) => id !== nextIds[index])
    ) {
      order.delete(0, order.length);
      order.push(nextIds);
    }
    return;
  }

  if (isPlainObject(value)) {
    if (!(current instanceof Y.Map) || isListMap(current)) {
      parent.set(key, toYValue(value, key, itemOf));
      return;
    }
    const currentMap = current as Y.Map<unknown>;
    const collaborative = itemOf !== undefined && COLLABORATIVE_TEXT_LISTS.has(itemOf);
    const formatted = collaborative ? applyFormattedText(currentMap, value, null) : null;
    if (collaborative && formatted === null) dropFormatting(currentMap);
    for (const existing of Array.from(currentMap.keys())) {
      if ((existing === FORMAT_MARKER || existing === FORMAT_TAIL) && formatted !== null) continue;
      if (!hasJsonProperty(value, existing)) currentMap.delete(existing);
    }
    for (const [childKey, childValue] of Object.entries(value)) {
      if (formatted !== null && (childKey === formatted.owned || childKey === COLLABORATIVE_TEXT_KEY)) continue;
      if (childValue !== undefined) applyJsonEntry(currentMap, childKey, childValue, undefined, itemOf);
    }
    return;
  }

  if (Array.isArray(value)) {
    // Non-keyed arrays are replaced only when they actually differ, so an
    // untouched list never produces an update.
    if (current instanceof Y.Array && jsonEquals(yToJson(current), value)) {
      return;
    }
    parent.set(key, toYValue(value, key, childArrayContext(key, parentItemOf)));
    return;
  }

  if (typeof value === "string" && isCollaborativeTextField(key, parentItemOf)) {
    if (current instanceof Y.Text) {
      spliceYTextKeepingUndrawn(current, value);
      return;
    }
    // A legacy scalar (or absent) text becomes a Y.Text on its first change;
    // an unchanged one stays as it is so a re-emitted document writes nothing.
    if (current !== value) parent.set(key, new Y.Text(value));
    return;
  }

  if (current instanceof Y.Map || current instanceof Y.Array || current instanceof Y.Text) {
    parent.set(key, value);
    return;
  }
  if (!scalarEquals(current, value)) {
    parent.set(key, value);
  }
}

// ---------------------------------------------------------------------------
// Delta application
//
// `applyJsonToYMap` writes a document as a REPLACEMENT: keys absent from the
// incoming object are deleted. For a shared room that is wrong — the incoming
// object is ONE member's view, and a key missing from it is usually a peer's
// addition this member has not ingested yet, not a deletion. Publishing that

//
// The delta form takes BOTH the document being published and the document the
// author last knew about, so it can tell the two apart:
//   - changed / added: differs from `previous`      -> written
//   - deleted:         present in `previous`, gone  -> deleted
//   - unknown:         in neither                   -> LEFT ALONE (peer data)
// ---------------------------------------------------------------------------

/** Apply only what changed between `previous` and `next`. Returns true when
 *  anything was written. Must run inside a transaction. */
/** `applyJsonDelta` for a workbook shard: its table's `columns` and `rowIds` merged entry by entry. */
export function applyWorkbookJsonDelta(...args: Parameters<typeof applyJsonDelta>): ReturnType<typeof applyJsonDelta> {
  return withWorkbookListKeys(() => applyJsonDelta(...args));
}

export function applyJsonDelta(
  target: Y.Map<unknown>,
  next: Record<string, JsonValue>,
  previous: Record<string, JsonValue>,
  options?: {
    /** This member's text edits, written where they were typed (see
     *  `CollaborativeTextEdit`) instead of where a string comparison puts
     *  them. An edit that is not exactly the change of its text is ignored. */
    textEdits?: ReadonlyMap<Y.Text, CollaborativeTextEdit>;
    /** An edit in `textEdits` whose base is not `previous`'s text -- the
     *  author typed before a peer's characters that reached the room were
     *  shown to them -- is written where it was typed, moved over the peer's
     *  characters (a later part's room, whose base is the room's own latest
     *  content). Several notes of one text must then come as one edit
     *  (`collaborativeTextEditsFor`). */
    rebaseStaleEdits?: boolean;
    /** Collaborators' characters the editor may not have drawn: a text's
     *  comparison with the room never deletes them (`UndrawnTextItems`). */
    undrawn?: UndrawnTextItems;
    /** A text this write could not merge with the room's without guessing
     *  where a change goes (`mergeText3` null): the room's text is kept as it
     *  is, nothing of the writer's is written into it, and this is told --
     *  the writer keeps its text and treats it as a conflict (TRIAGE 47). */
    onAmbiguousText?: (write: AmbiguousTextWrite) => AmbiguousTextChoice;
  },
): boolean {
  if (options?.onAmbiguousText) {
    const outer = ambiguousTextHandler;
    ambiguousTextHandler = options.onAmbiguousText;
    try {
      return applyJsonDelta(target, next, previous, { ...options, onAmbiguousText: undefined });
    } finally {
      ambiguousTextHandler = outer;
    }
  }
  if (options?.undrawn) {
    const outer = undrawnTextItems;
    undrawnTextItems = options.undrawn;
    try {
      return applyJsonDelta(target, next, previous, { ...options, undrawn: undefined });
    } finally {
      undrawnTextItems = outer;
    }
  }
  if (options?.textEdits?.size) {
    const outer = exactTextEdits;
    const outerRebase = rebaseStaleTextEdits;
    exactTextEdits = options.textEdits;
    rebaseStaleTextEdits = options.rebaseStaleEdits === true;
    try {
      return applyJsonDelta(target, next, previous);
    } finally {
      exactTextEdits = outer;
      rebaseStaleTextEdits = outerRebase;
    }
  }
  const outerLabels = labelsFromCreation;
  labelsFromCreation = outerLabels || roomLabelsFromCreation(target);
  try {
    let touched = false;
    for (const key of Object.keys(previous)) {
      if (hasJsonProperty(previous, key) && !hasJsonProperty(next, key) && target.has(key)) {
        target.delete(key);
        touched = true;
      }
    }
    for (const [key, value] of Object.entries(next)) {
      if (value === undefined) continue;
      if (key in previous && jsonEquals(value, previous[key])) continue;
      if (applyJsonDeltaEntry(target, key, value, previous[key])) touched = true;
    }
    return touched;
  } finally {
    labelsFromCreation = outerLabels;
  }
}


// ---------------------------------------------------------------------------
// Collaborative character and paragraph formatting
//
// A slide object's formatting -- its `runs` (a partition of `text`) or its
// `paragraphs` (each paragraph's settings and runs) -- was one value: two
// people formatting different words of one text box at once kept one
// person's value, and the other's bold, colour or alignment was lost. When
// the formatting is canonical (see `encodeFormatting`) it is stored as the
// Y.Text's own formatting instead and the block map says which kind
// (`FORMAT_MARKER`): each run style key is an attribute of the characters it
// covers; each paragraph setting an attribute (`PARAGRAPH_ATTRIBUTE` + key) of
// the line break that ends the paragraph, or of the block's `FORMAT_TAIL` map
// for the last paragraph, which ends without one. Concurrent formatting then
// merges by character and by attribute. Other formatting stays a value, as
// before. The server adapter (page_causal_crdt.py) reads and writes the same
// model.
// ---------------------------------------------------------------------------

const RUNS_KEY = "runs";
const PARAGRAPHS_KEY = "paragraphs";
export const FORMAT_MARKER = "__mrn_format__";
export const FORMAT_TAIL = "__mrn_tail__";
/** Prefix of a paragraph setting's attribute; never a run style key. */
const PARAGRAPH_ATTRIBUTE = "¶";
/** The paragraph has runs (else its words are plain). */
const PARAGRAPH_RUNS_FLAG = `${PARAGRAPH_ATTRIBUTE}runs`;

type FormatKind = "runs" | "paragraphs";
type Attributes = Record<string, JsonValue>;
/**
 * A block's formatting as attributes: one per UTF-16 unit of `text`, and for
 * paragraphs the last paragraph's (`tail`).
 */
type Formatting = { kind: FormatKind; units: Attributes[]; tail: Attributes | null };

const ownedKey = (kind: FormatKind) => (kind === "runs" ? RUNS_KEY : PARAGRAPHS_KEY);

function formatKindOf(block: Y.Map<unknown>): FormatKind | null {
  const kind = block.get(FORMAT_MARKER);
  return kind === "runs" || kind === "paragraphs" ? kind : null;
}

function stableJson(value: JsonValue | undefined): string {
  if (isPlainObject(value)) {
    return `{${Object.keys(value).filter((key) => value[key] !== undefined).sort().map((key) => `${JSON.stringify(key)}:${stableJson(value[key])}`).join(",")}}`;
  }
  if (Array.isArray(value)) return `[${value.map((item) => stableJson(item)).join(",")}]`;
  return JSON.stringify(value ?? null);
}

/** Each run's attributes, or null when `runs` over `text` are not canonical. */
function canonicalRunAttributes(text: string, runs: unknown): Attributes[] | null {
  if (!Array.isArray(runs)) return null;
  let joined = "";
  let previous: string | null = null;
  const out: Attributes[] = [];
  for (const run of runs) {
    if (!isPlainObject(run)) return null;
    if (Object.keys(run).some((key) => key !== "text" && key !== "style")) return null;
    if (typeof run.text !== "string" || run.text.length === 0) return null;
    let attrs: Attributes = {};
    if (hasJsonProperty(run, "style")) {
      const style = run.style;
      if (!isPlainObject(style) || Object.keys(style).length === 0) return null;
      for (const [key, value] of Object.entries(style)) {
        if (value === null || value === undefined || key.startsWith(PARAGRAPH_ATTRIBUTE)) return null;
      }
      attrs = style;
    }
    const key = stableJson(attrs);
    if (key === previous) return null;
    previous = key;
    joined += run.text;
    for (let index = 0; index < run.text.length; index += 1) out.push(attrs);
  }
  return joined === text ? out : null;
}

/** A paragraph's settings as attributes, or null when they cannot be. */
function paragraphAttributes(paragraph: Record<string, JsonValue>): Attributes | null {
  const attrs: Attributes = {};
  for (const [key, value] of Object.entries(paragraph)) {
    if (key === "text" || key === RUNS_KEY || value === undefined) continue;
    if (value === null || key.startsWith(PARAGRAPH_ATTRIBUTE)) return null;
    attrs[`${PARAGRAPH_ATTRIBUTE}${key}`] = value;
  }
  if (hasJsonProperty(paragraph, RUNS_KEY)) attrs[PARAGRAPH_RUNS_FLAG] = true;
  return attrs;
}

/**
 * A block's formatting as attributes of its text, or null when it cannot be
 * (it stays a value). Paragraphs are canonical when each is an object whose
 * `text` holds no line break, they join with line breaks into `text`, no
 * setting is null, and their runs (where present) are canonical; runs when
 * each is `{text, style?}` with words, no style value null, no two
 * neighbours alike, and together exactly `text`.
 */
export function encodeFormatting(block: Record<string, JsonValue>): Formatting | null {
  const text = block.text;
  if (typeof text !== "string") return null;
  const paragraphs = block[PARAGRAPHS_KEY];
  if (Array.isArray(paragraphs) && paragraphs.length > 0) {
    const units: Attributes[] = [];
    let tail: Attributes | null = null;
    let joined = "";
    let canonical = true;
    paragraphs.forEach((paragraph, index) => {
      if (!canonical) return;
      if (!isPlainObject(paragraph) || typeof paragraph.text !== "string" || paragraph.text.includes("\n")) {
        canonical = false;
        return;
      }
      const attrs = paragraphAttributes(paragraph);
      const runs = hasJsonProperty(paragraph, RUNS_KEY)
        ? paragraph.text.length === 0 && Array.isArray(paragraph.runs) && paragraph.runs.length === 0
          ? []
          : canonicalRunAttributes(paragraph.text, paragraph.runs)
        : Array.from({ length: paragraph.text.length }, () => ({}));
      if (!attrs || !runs) {
        canonical = false;
        return;
      }
      units.push(...runs);
      joined += paragraph.text;
      if (index < paragraphs.length - 1) {
        units.push(attrs);
        joined += "\n";
      } else {
        tail = attrs;
      }
    });
    if (canonical && joined === text) return { kind: "paragraphs", units, tail };
  }
  if (hasJsonProperty(block, RUNS_KEY)) {
    const runs = block[RUNS_KEY];
    const units = text.length === 0 && Array.isArray(runs) && runs.length === 0 ? [] : canonicalRunAttributes(text, runs);
    if (units) return { kind: "runs", units, tail: null };
  }
  return null;
}

type DeltaOp = { insert?: unknown; attributes?: Attributes };

function runStyleOf(attributes: Attributes | undefined): Attributes {
  const style: Attributes = {};
  for (const [key, value] of Object.entries(attributes ?? {})) {
    if (!key.startsWith(PARAGRAPH_ATTRIBUTE)) style[key] = value;
  }
  return style;
}

function appendRun(runs: Array<{ text: string; style?: Attributes }>, text: string, style: Attributes): void {
  if (text.length === 0) return;
  const last = runs[runs.length - 1];
  if (last && jsonEquals((last.style ?? {}) as JsonValue, style as JsonValue)) {
    last.text += text;
    return;
  }
  runs.push(Object.keys(style).length > 0 ? { text, style: { ...style } } : { text });
}

/** The block's formatting read back from its text (and tail). */
function decodeFormatting(kind: FormatKind, text: Y.Text, tail: unknown): JsonValue {
  const ops = text.toDelta() as DeltaOp[];
  if (kind === "runs") {
    const runs: Array<{ text: string; style?: Attributes }> = [];
    for (const op of ops) if (typeof op.insert === "string") appendRun(runs, op.insert, runStyleOf(op.attributes));
    return runs as JsonValue;
  }
  type Paragraph = { text: string; runs: Array<{ text: string; style?: Attributes }>; attrs: Attributes | null };
  const paragraphs: Paragraph[] = [{ text: "", runs: [], attrs: null }];
  const settingsOf = (attributes: Attributes | undefined): Attributes | null => {
    const out: Attributes = {};
    for (const [key, value] of Object.entries(attributes ?? {})) if (key.startsWith(PARAGRAPH_ATTRIBUTE)) out[key] = value;
    return Object.keys(out).length > 0 ? out : null;
  };
  for (const op of ops) {
    if (typeof op.insert !== "string") continue;
    const pieces = op.insert.split("\n");
    pieces.forEach((piece, index) => {
      const current = paragraphs[paragraphs.length - 1]!;
      current.text += piece;
      appendRun(current.runs, piece, runStyleOf(op.attributes));
      if (index < pieces.length - 1) {
        current.attrs = settingsOf(op.attributes);
        paragraphs.push({ text: "", runs: [], attrs: null });
      }
    });
  }
  paragraphs[paragraphs.length - 1]!.attrs = tail instanceof Y.Map ? settingsOf(tail.toJSON() as Attributes) : null;
  // A paragraph whose break carries no settings (one a peer's concurrent
  // edit split off) takes its neighbour's, as a paragraph split by Enter
  // does in PowerPoint.
  paragraphs.forEach((paragraph, index) => {
    if (paragraph.attrs) return;
    for (let at = index - 1; at >= 0; at -= 1) {
      if (paragraphs[at]!.attrs) {
        paragraph.attrs = paragraphs[at]!.attrs;
        return;
      }
    }
    paragraph.attrs = paragraphs.slice(index + 1).find((other) => other.attrs)?.attrs ?? {};
  });
  return paragraphs.map((paragraph) => {
    const out: Attributes = { text: paragraph.text };
    let hasRuns = false;
    for (const [key, value] of Object.entries(paragraph.attrs ?? {})) {
      if (key === PARAGRAPH_RUNS_FLAG) hasRuns = value === true;
      else out[key.slice(PARAGRAPH_ATTRIBUTE.length)] = value;
    }
    if (hasRuns) out[RUNS_KEY] = paragraph.runs as JsonValue;
    return out;
  }) as JsonValue;
}

/** Per UTF-16 unit, the attributes the text holds there. */
function attributesByUnit(text: Y.Text): Attributes[] {
  const out: Attributes[] = [];
  for (const op of text.toDelta() as DeltaOp[]) {
    if (typeof op.insert !== "string") continue;
    for (let index = 0; index < op.insert.length; index += 1) out.push(op.attributes ?? {});
  }
  return out;
}

/** The patch that turns `current` attributes into `wanted` (null removes). */
function attributePatch(current: Attributes, wanted: Attributes): Record<string, JsonValue | null> | null {
  const patch: Record<string, JsonValue | null> = {};
  for (const [key, value] of Object.entries(wanted)) {
    if (!hasJsonProperty(current, key) || !jsonEquals(current[key] as JsonValue, value)) patch[key] = value;
  }
  for (const key of Object.keys(current)) if (!hasJsonProperty(wanted, key)) patch[key] = null;
  return Object.keys(patch).length > 0 ? patch : null;
}

/** The attributes the author changed from `had` to `wanted` (null removes). */
function changedAttributes(had: Attributes, wanted: Attributes): Record<string, JsonValue | null> | null {
  const changed: Record<string, JsonValue | null> = {};
  for (const key of new Set([...Object.keys(had), ...Object.keys(wanted)])) {
    const was = hasJsonProperty(had, key) ? had[key] : undefined;
    const is = hasJsonProperty(wanted, key) ? wanted[key] : undefined;
    if (was !== undefined && is !== undefined && jsonEquals(was, is)) continue;
    changed[key] = is === undefined ? null : is;
  }
  return Object.keys(changed).length > 0 ? changed : null;
}

function tailAttributes(block: Y.Map<unknown>): Attributes {
  const tail = block.get(FORMAT_TAIL);
  return tail instanceof Y.Map ? (tail.toJSON() as Attributes) : {};
}

/** Write each unit's patch (`at` in the room's text; the text's length is the tail). */
function writePatches(
  block: Y.Map<unknown>,
  text: Y.Text,
  patches: ReadonlyArray<{ at: number; patch: Record<string, JsonValue | null> }>,
): boolean {
  let touched = false;
  const length = text.length;
  let at = 0;
  while (at < patches.length) {
    const first = patches[at]!;
    if (first.at >= length) {
      let tail = block.get(FORMAT_TAIL);
      if (!(tail instanceof Y.Map)) {
        tail = new Y.Map<unknown>();
        block.set(FORMAT_TAIL, tail);
      }
      for (const [key, value] of Object.entries(first.patch)) {
        if (value === null) (tail as Y.Map<unknown>).delete(key);
        else (tail as Y.Map<unknown>).set(key, value);
      }
      touched = true;
      at += 1;
      continue;
    }
    const key = stableJson(first.patch as JsonValue);
    let end = at + 1;
    while (
      end < patches.length &&
      patches[end]!.at < length &&
      patches[end]!.at === patches[end - 1]!.at + 1 &&
      stableJson(patches[end]!.patch as JsonValue) === key
    ) {
      end += 1;
    }
    text.format(first.at, end - at, first.patch);
    touched = true;
    at = end;
  }
  return touched;
}

/** Make the text's formatting exactly `wanted` (the text already reads as the author's). */
function syncFormatting(block: Y.Map<unknown>, text: Y.Text, wanted: Formatting): boolean {
  const current = attributesByUnit(text);
  const patches: Array<{ at: number; patch: Record<string, JsonValue | null> }> = [];
  wanted.units.forEach((attrs, index) => {
    const patch = attributePatch(current[index] ?? {}, attrs);
    if (patch) patches.push({ at: index, patch });
  });
  let touched = writePatches(block, text, patches);
  if (wanted.tail) {
    const patch = attributePatch(tailAttributes(block), wanted.tail);
    if (patch && writePatches(block, text, [{ at: text.length, patch }])) touched = true;
  } else if (block.has(FORMAT_TAIL)) {
    block.delete(FORMAT_TAIL);
    touched = true;
  }
  return touched;
}

/**
 * The author changed the formatting from `before` (over `previousText`) to
 * `after` (over `nextText`); the room's text now holds the author's splice
 * and whatever peers typed. Only the attributes the author changed are
 * written, where those characters now stand: a peer's formatting of other
 * words, or of other attributes of the same words, stays. Without `before`
 * (no base of this kind) the author's formatting is written whole, still
 * only where the author's characters stand.
 */
function applyFormattingDelta(
  block: Y.Map<unknown>,
  text: Y.Text,
  previousText: string,
  before: Formatting | null,
  nextText: string,
  after: Formatting,
): boolean {
  const room = text.toString();
  const roomUnits = attributesByUnit(text);
  const roomTail = tailAttributes(block);
  const edit = exactTextEdits?.get(text);
  const author = edit && validTextEdit(edit, previousText, nextText)
    ? { start: edit.start, end: edit.end, insert: edit.insert }
    : textSplice(previousText, nextText);
  const toRoom = textSplice(nextText, room);
  const insertedEnd = author.start + author.insert.length;
  const withTail = after.kind === "paragraphs";
  const patches: Array<{ at: number; patch: Record<string, JsonValue | null> }> = [];
  const last = withTail ? nextText.length : nextText.length - 1;
  for (let index = 0; index <= last; index += 1) {
    const isTail = index === nextText.length;
    // Where this character of the author's text stands in the room now.
    if (!isTail && index >= toRoom.start && index < toRoom.end) continue; // a peer changed it
    const roomIndex = isTail ? room.length : index < toRoom.start ? index : index - (toRoom.end - toRoom.start) + toRoom.insert.length;
    const wanted = (isTail ? after.tail : after.units[index]) ?? {};
    let patch: Record<string, JsonValue | null> | null;
    if (!before || (!isTail && index >= author.start && index < insertedEnd)) {
      // Characters the author typed (or no base): exactly as the author has them.
      patch = attributePatch((isTail ? roomTail : roomUnits[roomIndex]) ?? {}, wanted);
    } else {
      const previousIndex = isTail
        ? previousText.length
        : index < author.start ? index : index - author.insert.length + (author.end - author.start);
      const had = (previousIndex === previousText.length ? before.tail : before.units[previousIndex]) ?? {};
      patch = changedAttributes(had, wanted);
    }
    if (patch) patches.push({ at: roomIndex, patch });
  }
  let touched = writePatches(block, text, patches);
  if (!withTail && block.has(FORMAT_TAIL)) {
    block.delete(FORMAT_TAIL);
    touched = true;
  }
  return touched;
}

/**
 * Write a collaborative block's `text` and its formatting together.
 * `previous` is the author's last view of the block (delta mode), or null
 * (replace mode). Returns null when the formatting is not canonical (the
 * caller writes it as a value), else the key it owns and whether anything
 * was written.
 */
function applyFormattedText(
  block: Y.Map<unknown>,
  next: Record<string, JsonValue>,
  previous: Record<string, JsonValue> | null,
): { owned: string; touched: boolean } | null {
  const wanted = encodeFormatting(next);
  if (!wanted) return null;
  const nextText = next.text as string;
  const owned = ownedKey(wanted.kind);
  let touched = false;
  let current = block.get(COLLABORATIVE_TEXT_KEY);
  const previousText = previous && typeof previous.text === "string" ? previous.text : null;
  if (!(current instanceof Y.Text)) {
    const created = new Y.Text();
    if (current === undefined) noteTextCreation(block, created);
    block.set(COLLABORATIVE_TEXT_KEY, created);
    current = created;
    touched = true;
  }
  const text = current as Y.Text;
  const kind = formatKindOf(block);
  // Formatting set as a value by a writer of the older model is read as
  // written; on this write it moves into the text.
  const valueFormatting = block.has(owned);
  if (previousText !== null) {
    // Keys are inserted with the formatting they are to have (see insertFormatting).
    const outerFormatting = insertFormatting;
    insertFormatting = wanted;
    const refusedBefore = strictTextRefusals;
    try {
      if (applyTextDelta(block, COLLABORATIVE_TEXT_KEY, text, nextText, previousText)) touched = true;
    } finally {
      insertFormatting = outerFormatting;
    }
    // Its words refused (a strict edit over a collaborator's change): the room
    // keeps them with their formatting.
    if (strictTextRefusals !== refusedBefore) return { owned, touched };
    // An edit typed on a text the room had moved past (see applyTextDelta):
    // the formatting is measured from that text, and the author's earlier
    // formatting is not known of it -- the author's characters are written
    // as they have them, the peer's stay as the peer has them.
    const typedOn = staleEditBase(exactTextEdits?.get(text), previousText, nextText);
    const before = typedOn === null && kind === wanted.kind && !valueFormatting && previous ? encodeFormatting(previous) : null;
    if (applyFormattingDelta(block, text, typedOn ?? previousText, before?.kind === wanted.kind ? before : null, nextText, wanted)) touched = true;
  } else {
    const outerFormatting = insertFormatting;
    insertFormatting = wanted;
    try {
      if (spliceYTextKeepingUndrawn(text, nextText)) touched = true;
    } finally {
      insertFormatting = outerFormatting;
    }
    if (syncFormatting(block, text, wanted)) touched = true;
  }
  if (valueFormatting) {
    block.delete(owned);
    touched = true;
  }
  if (kind !== wanted.kind) {
    block.set(FORMAT_MARKER, wanted.kind);
    touched = true;
  }
  return { owned, touched };
}

/** The formatting leaves the text (it is a value again, or gone). */
function dropFormatting(block: Y.Map<unknown>): boolean {
  if (!block.has(FORMAT_MARKER) && !block.has(FORMAT_TAIL)) return false;
  const text = block.get(COLLABORATIVE_TEXT_KEY);
  if (text instanceof Y.Text) {
    const patches: Array<{ at: number; patch: Record<string, JsonValue | null> }> = [];
    attributesByUnit(text).forEach((attrs, index) => {
      const patch = attributePatch(attrs, {});
      if (patch) patches.push({ at: index, patch });
    });
    writePatches(block, text, patches);
  }
  block.delete(FORMAT_MARKER);
  block.delete(FORMAT_TAIL);
  return true;
}











interface KeyedCreation {
  items: Y.Map<unknown>;
  id: string;
  /** The entry as the room holds it for this member now. */
  value: Y.Map<unknown>;
  itemOf: string;
  at: number;
  /** The entry as it last stood (after this member's or a peer's change). */
  last: Record<string, JsonValue>;
  /** This member's own changes of the entry since creating it, in order:
   * what is written again over an entry kept instead of it. A peer's change
   * is never one (a peer whose entry was dropped writes its own). */
  steps: Array<{ before: Record<string, JsonValue>; after: Record<string, JsonValue> }>;
  /** The transaction that created it, while it runs (`noteKeyedCreationEdits`). */
  transaction: Y.Transaction | null;
  /** How many of `steps` are keys the creation itself held. */
  included: number;
}

interface KeyedCreationWatch {
  localOrigin: unknown;
  ttlMs: number;
  creations: KeyedCreation[];
  /** Keyed lists this member created where none was (`noteKeyedListCreation`). */
  lists: KeyedListCreation[];
  /** Texts this member created in a container that held none (`noteTextCreation`). */
  texts: TextCreation[];
}















interface TextCreation {
  /** The container (a slide object's map, a table cell's). */
  map: Y.Map<unknown>;
  itemOf: string;
  /** The text as the room holds it for this member now. */
  value: Y.Text;
  at: number;
  /** The container as it last stood. */
  last: Record<string, JsonValue>;
  /** This member's own changes of the container since (and with) the
   * creation, in order. */
  steps: Array<{ before: Record<string, JsonValue>; after: Record<string, JsonValue> }>;
  /** The transaction that created it, while it runs. */
  transaction: Y.Transaction | null;
}

/** The container `map` is about to be given the text `created` where it
 * holds none (called before the write, inside this member's transaction). */
function noteTextCreation(map: Y.Map<unknown>, created: Y.Text): void {
  const doc = map.doc;
  const watch = doc ? keyedCreationWatches.get(doc) : undefined;
  if (!doc || !watch || !doc._transaction || doc._transaction.origin !== watch.localOrigin) return;
  if (isListMap(map)) return;
  const path = jsonPathOf(map);
  const n = path.length;
  const itemOf = n >= 2 && path[n - 2] === "blocks" ? "blocks"
    : n >= 5 && path[n - 3] === "rows" && path[n - 5] === "blocks" ? TABLE_CELL
    : null;
  if (!itemOf) return;
  const before = yToJson(map);
  if (!isPlainObject(before)) return;
  // No words yet: the creation is this member's first change of them, read
  // as typed into none (formatting of words that are not there is nothing).
  const last: Record<string, JsonValue> = { ...before, [COLLABORATIVE_TEXT_KEY]: "" };
  delete last[RUNS_KEY];
  delete last[PARAGRAPHS_KEY];
  watch.texts = watch.texts.filter((entry) => entry.map !== map);
  watch.texts.push({ map, itemOf, value: created, at: Date.now(), last, steps: [], transaction: doc._transaction });
}

/**
 * One of this member's steps of a container whose text was dropped, written
 * again into the text kept. A change of the words is written as the key it
 * was, where it now stands in the kept words: behind the character it was
 * typed after, the peer's characters at that place kept after it
 * (`carryTextEditThroughDeltas`; the peer's words are the one stretch the
 * kept text holds beyond this member's, so the comparison that finds them
 * is no guess). With its formatting when the two containers' formatting is
 * of one kind, else as plain letters -- never left out. Any other change is
 * written as a delta.
 */
function replayTextCreationStep(
  entry: TextCreation,
  step: { before: Record<string, JsonValue>; after: Record<string, JsonValue> },
): void {
  const { before, after } = step;
  const map = entry.map;
  const words = entry.value;
  const was = typeof before.text === "string" ? before.text : "";
  if (typeof after.text !== "string" || after.text === was) {
    // No change of the words (a format, a frame grown): the other fields.
    if (typeof after.text === "string") {
      const room = yToJson(map) as Record<string, JsonValue>;
      const rest = (value: Record<string, JsonValue>) => {
        const out = { ...value };
        for (const key of TEXT_CONTAINER_WORD_KEYS) delete out[key];
        return out;
      };
      applyMapDelta(map, { ...room, ...rest(after) }, { ...room, ...rest(before) }, entry.itemOf);
    }
    return;
  }
  const room = yToJson(map) as Record<string, JsonValue>;
  const roomText = words.toString();
  const splice = textSplice(was, after.text);
  const carried = roomText === was
    ? { start: splice.start, end: splice.end }
    : carryTextEditThroughDeltas(was, splice, [spliceAsDelta(textSplice(was, roomText))]);
  // Words this member's own state does not explain (three windows at once):
  // the key goes to the end of what it can still be placed in.
  const at = carried ?? { start: Math.min(splice.start, roomText.length), end: Math.min(splice.start, roomText.length) };
  const previous = { ...before, [COLLABORATIVE_TEXT_KEY]: was };
  const roomNext = carried ? textContainerWithEditAt(room, previous, after, { base: was, ...splice }, at) : null;
  if (roomNext &&
      writeTextContainerMap(map, entry.itemOf, room, roomNext, { base: roomText, start: at.start, end: at.end, insert: splice.insert })) {
    return;
  }
  writeSplices(words, [{ start: at.start, end: at.end, insert: splice.insert }]);
}

/**
 * A keyed list this member created at a key that held none -- a deck's
 * first Replace Fonts entry, say. A peer that created the same key at once
 * wrote a list of its own there, and of two concurrent writes of one key Yjs
 * keeps one whole: the entries this member put in its list were gone with it.
 * The member writes them again into the list kept (by id, after the kept
 * list's own), so both members' entries are there, each once.
 */
interface KeyedListCreation {
  parent: Y.Map<unknown>;
  key: string;
  /** The list as the room holds it for this member now. */
  value: Y.Map<unknown>;
  at: number;
  /** Its entries as they last stood. */
  last: JsonValue[];
}

function noteKeyedListCreation(parent: Y.Map<unknown>, key: string): void {
  const doc = parent.doc;
  const watch = doc ? keyedCreationWatches.get(doc) : undefined;
  if (!doc || !watch || doc._transaction?.origin !== watch.localOrigin) return;
  const value = parent.get(key);
  if (!(value instanceof Y.Map) || !isListMap(value)) return;
  watch.lists.push({ parent, key, value, at: Date.now(), last: yToJson(value) as JsonValue[] });
}

const keyedCreationWatches = new WeakMap<Y.Doc, KeyedCreationWatch>();

function noteKeyedCreation(items: Y.Map<unknown>, id: string, item: JsonValue, itemOf: string): void {
  const doc = items.doc;
  const watch = doc ? keyedCreationWatches.get(doc) : undefined;
  if (!doc || !watch || doc._transaction?.origin !== watch.localOrigin || !isPlainObject(item)) return;
  const value = items.get(id);
  if (!(value instanceof Y.Map) || isListMap(value)) return;
  watch.creations.push({
    items, id, value, itemOf, at: Date.now(), last: yToJson(value) as Record<string, JsonValue>, steps: [],
    transaction: doc._transaction, included: 0,
  });
}











function replayKeyedCreationStep(
  entry: KeyedCreation,
  step: { before: Record<string, JsonValue>; after: Record<string, JsonValue> },
): void {
  const { before, after } = step;
  const map = entry.value;
  const words = map.get(COLLABORATIVE_TEXT_KEY);
  if (words instanceof Y.Text && typeof before.text === "string" && typeof after.text === "string" &&
      before.text !== after.text) {
    const room = yToJson(map) as Record<string, JsonValue>;
    const roomText = words.toString();
    const splice = textSplice(before.text, after.text);
    const edit = { base: before.text, ...splice };
    const peer = textSplice(before.text, roomText);
    const carried = roomText === before.text
      ? { start: splice.start, end: splice.end }
      : carryTextEditThroughDeltas(before.text, splice, [spliceAsDelta(peer)]);
    const roomNext = carried ? textContainerWithEditAt(room, before, after, edit, carried) : null;
    if (carried && roomNext &&
        writeTextContainerMap(map, entry.itemOf, room, roomNext, { base: roomText, start: carried.start, end: carried.end, insert: splice.insert })) {
      return;
    }
  }
  applyMapDelta(map, after, before, entry.itemOf);
}

/** A splice of a text as a Y.Text delta of it. */
function spliceAsDelta({ start, end, insert }: TextSplice): CollaborativeTextDeltaOp[] {
  const delta: CollaborativeTextDeltaOp[] = [];
  if (start > 0) delta.push({ retain: start });
  if (end > start) delta.push({ delete: end - start });
  if (insert) delta.push({ insert });
  return delta;
}












export function noteKeyedCreationEdits(
  root: Y.Map<unknown>,
  edits: ReadonlyArray<{ path: readonly string[]; container?: { previous: Record<string, JsonValue>; next: Record<string, JsonValue> } }>,
): void {
  const doc = root.doc;
  const watch = doc ? keyedCreationWatches.get(doc) : undefined;
  const transaction = doc?._transaction ?? null;
  if (!watch || !transaction || watch.creations.length === 0) return;
  for (const edit of edits) {
    if (!edit.container) continue;
    const container = sharedNodeAt(root, edit.path.slice(0, -1));
    if (!(container instanceof Y.Map)) continue;
    // The entry holding the container (a block, or the block of a cell),
    // and the container's place in it.
    let entry: KeyedCreation | undefined;
    const inside: string[] = [];
    let node = container as unknown as Y.AbstractType<unknown>;
    for (;;) {
      entry = watch.creations.find((creation) => creation.value === node && creation.transaction === transaction);
      if (entry) break;
      const item = node._item;
      const parent = item?.parent;
      if (!item || !(parent instanceof Y.AbstractType)) break;
      if (parent instanceof Y.Array) inside.unshift(String(parent.toArray().indexOf(node)));
      else if (typeof item.parentSub === "string" && item.parentSub !== LIST_ITEMS) inside.unshift(item.parentSub);
      node = parent as Y.AbstractType<unknown>;
    }
    if (!entry) continue;
    const created = yToJson(entry.value) as Record<string, JsonValue>;
    const before = inside.length === 0 ? edit.container.previous
      : withJsonValueAt(created, inside, edit.container.previous) as Record<string, JsonValue>;
    const after = inside.length === 0 ? edit.container.next
      : withJsonValueAt(created, inside, edit.container.next) as Record<string, JsonValue>;
    entry.steps.splice(entry.included, 0, { before, after });
    entry.included += 1;
  }
}

/**
 * Watch the entries this member creates in `root`'s keyed lists: when a
 * peer's concurrent write of the same id is the one the room keeps, this
 * member writes its own changes of the entry again -- each of its steps
 * since creating it (typing, formatting, its Undo and Redo), in order --
 * over the entry kept. Peers' changes are not this member's to write: of
 * three windows converting at once, each whose entry was dropped writes only
 * its own, as many times as its entry (or the one it wrote into) is dropped,
 * and a window that changed nothing writes nothing.
 *
 * The repair is a transaction of this member's own (`localOrigin`, so it is
 * a step of its Undo history and is sent to the room as its input), begun
 * while the peer's update is being cleaned up -- after Yjs has closed that
 * transaction (`doc._transaction` is null in `beforeObserverCalls`), so it
 * is not merged into it -- and run at once, before the peer's update is
 * handed to the room's observers: the editor is handed the room with this
 * member's words still in it. Returns the function that stops watching.
 */
export function watchConcurrentKeyedCreations(
  root: Y.Map<unknown>,
  options: { localOrigin: unknown; ttlMs?: number },
): () => void {
  const doc = root.doc;
  if (!doc) throw new Error("watchConcurrentKeyedCreations requires an attached document.");
  const watch: KeyedCreationWatch = {
    localOrigin: options.localOrigin, ttlMs: options.ttlMs ?? 120_000, creations: [], lists: [], texts: [],
  };
  keyedCreationWatches.set(doc, watch);
  let repairing = false;
  const afterTransaction = (transaction: Y.Transaction) => {
    for (const entry of watch.creations) if (entry.transaction === transaction) entry.transaction = null;
    if (watch.lists.length > 0 && !repairing) {
      const now = Date.now();
      watch.lists = watch.lists.filter((list) => now - list.at <= watch.ttlMs);
      for (const list of watch.lists) {
        if (list.parent.get(list.key) === list.value) list.last = yToJson(list.value) as JsonValue[];
      }
    }
    if (watch.texts.length > 0 && !repairing) {
      const now = Date.now();
      watch.texts = watch.texts.filter((entry) => now - entry.at <= watch.ttlMs);
      for (const entry of watch.texts) {
        const creating = entry.transaction === transaction;
        if (creating) entry.transaction = null;
        if (entry.map.get(COLLABORATIVE_TEXT_KEY) !== entry.value) {
          // Its own later change took the text away (the label emptied), or
          // gave the container another: nothing of it to write again. A
          // peer's concurrent text is seen before the observers run.
          if (transaction.local) watch.texts = watch.texts.filter((other) => other !== entry);
          continue;
        }
        if (!creating && !transaction.changedParentTypes.has(entry.map as never)) continue;
        const after = yToJson(entry.map) as Record<string, JsonValue>;
        if (jsonEquals(after, entry.last)) continue;
        if (transaction.local) entry.steps.push({ before: entry.last, after });
        entry.last = after;
      }
    }
    if (watch.creations.length === 0 || repairing) return;
    const now = Date.now();
    watch.creations = watch.creations.filter((entry) => now - entry.at <= watch.ttlMs);
    for (const entry of watch.creations) {
      if (entry.items.get(entry.id) !== entry.value || !transaction.changedParentTypes.has(entry.value as never)) continue;
      const after = yToJson(entry.value) as Record<string, JsonValue>;
      if (jsonEquals(after, entry.last)) continue;
      // Any transaction of this document's own (typing, a format, an Undo or
      // Redo) is this member's step; a peer's update only moves `last` on.
      if (transaction.local) entry.steps.push({ before: entry.last, after });
      entry.last = after;
    }
  };
  const repairLists = () => {
    const writes: Array<{ list: KeyedListCreation; kept: Y.Map<unknown>; missing: JsonValue[] }> = [];
    for (const list of watch.lists) {
      const kept = list.parent.get(list.key);
      if (kept === list.value) continue;
      if (!(kept instanceof Y.Map) || !isListMap(kept)) {
        // Deleted, or no list any more: nothing to write into.
        watch.lists = watch.lists.filter((other) => other !== list);
        continue;
      }
      const items = kept.get(LIST_ITEMS) as Y.Map<unknown>;
      const missing = list.last.filter((entry) => {
        const id = isPlainObject(entry) ? entry.id : undefined;
        return typeof id === "string" && id.length > 0 && !items.has(id);
      });
      list.value = kept;
      if (missing.length) writes.push({ list, kept, missing });
      else list.last = yToJson(kept) as JsonValue[];
    }
    if (writes.length === 0) return;
    repairing = true;
    const outerLabels = labelsFromCreation;
    labelsFromCreation = roomLabelsFromCreation(root);
    try {
      doc.transact(() => {
        for (const { list, kept, missing } of writes) {
          const items = kept.get(LIST_ITEMS) as Y.Map<unknown>;
          const order = kept.get(LIST_ORDER) as Y.Array<string>;
          for (const entry of missing) {
            const id = (entry as Record<string, JsonValue>).id as string;
            items.set(id, toYValue(entry, undefined, list.key));
            if (holdsAbsentText(entry, list.key)) kept.set(ABSENT_TEXT_FLAG + id, true);
            order.push([id]);
          }
        }
      }, watch.localOrigin);
    } finally {
      repairing = false;
      labelsFromCreation = outerLabels;
    }
    for (const { list } of writes) list.last = yToJson(list.value) as JsonValue[];
  };
  const repairTexts = () => {
    const writes: TextCreation[] = [];
    for (const entry of watch.texts) {
      const kept = entry.map.get(COLLABORATIVE_TEXT_KEY);
      if (kept === entry.value) continue;
      if (!(kept instanceof Y.Text) || !entry.map.doc || entry.map._item?.deleted) {
        // Deleted by the peer (the label emptied, the object removed): no
        // text to write into.
        watch.texts = watch.texts.filter((other) => other !== entry);
        continue;
      }
      entry.value = kept;
      if (entry.steps.length > 0) writes.push(entry);
      else entry.last = yToJson(entry.map) as Record<string, JsonValue>;
    }
    if (writes.length === 0) return;
    repairing = true;
    try {
      doc.transact(() => {
        for (const entry of writes) {
          for (const step of entry.steps) replayTextCreationStep(entry, step);
        }
      }, watch.localOrigin);
    } finally {
      repairing = false;
    }
    for (const entry of writes) entry.last = yToJson(entry.map) as Record<string, JsonValue>;
  };
  const beforeObserverCalls = (transaction: Y.Transaction) => {
    if (transaction.local) return;
    if (watch.lists.length > 0) repairLists();
    if (watch.texts.length > 0) repairTexts();
    if (watch.creations.length === 0) return;
    const dropped = watch.creations.filter((entry) => entry.items.get(entry.id) !== entry.value);
    if (dropped.length === 0) return;
    const writes: KeyedCreation[] = [];
    for (const entry of dropped) {
      const kept = entry.items.get(entry.id);
      if (!(kept instanceof Y.Map) || isListMap(kept)) {
        // Deleted by the peer, or no longer an entry: nothing to write into.
        watch.creations = watch.creations.filter((other) => other !== entry);
        continue;
      }
      entry.value = kept;
      if (entry.steps.length > 0) writes.push(entry);
      else entry.last = yToJson(kept) as Record<string, JsonValue>;
    }
    if (writes.length === 0) return;
    repairing = true;
    try {
      doc.transact(() => {
        for (const entry of writes) {
          for (const step of entry.steps) replayKeyedCreationStep(entry, step);
        }
      }, watch.localOrigin);
    } finally {
      repairing = false;
    }
    for (const entry of writes) entry.last = yToJson(entry.value) as Record<string, JsonValue>;
  };
  doc.on("afterTransaction", afterTransaction);
  doc.on("beforeObserverCalls", beforeObserverCalls);
  return () => {
    doc.off("afterTransaction", afterTransaction);
    doc.off("beforeObserverCalls", beforeObserverCalls);
    if (keyedCreationWatches.get(doc) === watch) keyedCreationWatches.delete(doc);
    watch.creations = [];
    watch.lists = [];
    watch.texts = [];
  };
}

/**
 * A map's or an array's path in the page's JSON, read up its parents: a key of a map, an index of an array, the id
 * of a keyed list's entry (the list's own inner maps are not segments of the JSON).
 */
function jsonPathOf(map: Y.Map<unknown> | Y.Array<unknown>): string[] {
  type Node = { _item?: { parentSub?: string | null; parent?: unknown } | null };
  const path: string[] = [];
  let node: unknown = map;
  while (node) {
    const item = (node as Node)._item;
    if (!item) break;
    const parent = item.parent ?? null;
    if (parent instanceof Y.Map && parent.get(LIST_MARKER) === true && item.parentSub === LIST_ITEMS) {
      node = parent; // a keyed list's items map: its key is no segment (the entry's id is)
      continue;
    }
    if (item.parentSub !== null && item.parentSub !== undefined) path.unshift(item.parentSub);
    else if (parent instanceof Y.Array) path.unshift(String(parent.toArray().indexOf(node)));
    node = parent;
  }
  return path;
}

/** `itemOf` / `parentItemOf`: as for `applyJsonEntry`. */
function applyJsonDeltaEntry(
  parent: Y.Map<unknown>,
  key: string,
  next: JsonValue,
  previous: JsonValue | undefined,
  itemOf?: string,
  parentItemOf?: string,
): boolean {
  const current = parent.get(key);
  // A value registered to be written whole (`whole-value-paths`: a chart's data, a rectangle): last writer wins,
  // never merged entry by entry -- merged, two members replacing an entry of the same index each inserted theirs
  
  if (mayBeWholeValueKey(key) && isWholeValuePath([...jsonPathOf(parent), key])) {
    if (current !== undefined && jsonEquals(yToJson(current), next)) return false;
    parent.set(key, toYValue(next, key, itemOf));
    return true;
  }
  const nextIds =
    keyedListIds(next, key) ??
    (Array.isArray(next) && next.length === 0 && isListMap(current)
      ? []
      : null);

  // Keyed lists merge per id; only the ids the author actually touched are
  // written, so a peer's concurrently added entry survives.
  if (nextIds && isListMap(current)) {
    const order = current.get(LIST_ORDER) as Y.Array<string>;
    const items = current.get(LIST_ITEMS) as Y.Map<unknown>;
    const prevList = Array.isArray(previous) ? previous : [];
    const prevIds = keyedListIds(prevList, key) ?? [];
    const prevById = new Map(
      prevList.flatMap((item, index) => {
        const id = prevIds[index];
        return id ? [[id, item] as const] : [];
      }),
    );
    let touched = false;
    for (const [id] of prevById) {
      if (!nextIds.includes(id) && items.has(id)) {
        items.delete(id);
        touched = true;
      }
    }
    for (const [index, item] of (next as JsonValue[]).entries()) {
      const id = nextIds[index] as string;
      const before = prevById.get(id);
      if (before && jsonEquals(item, before)) continue;
      const created = before === undefined && !items.has(id);
      if (applyJsonDeltaEntry(items, id, item, before, key)) touched = true;
      if (created && holdsAbsentText(item, key) && items.get(id) instanceof Y.Map) current.set(ABSENT_TEXT_FLAG + id, true);
      if (created) noteKeyedCreation(items, id, item, key);
    }
    const currentOrder = order.toArray();
    const orderChangedLocally =
      prevIds.length !== nextIds.length ||
      prevIds.some((id, index) => id !== nextIds[index]);
    if (orderChangedLocally) {
      // Preserve ids the author never saw by appending them after the
      // author's ordering instead of dropping them.
      const unseen = currentOrder.filter(
        (id) => !nextIds.includes(id) && !prevIds.includes(id),
      );
      const merged = [...nextIds, ...unseen];
      if (
        currentOrder.length !== merged.length ||
        currentOrder.some((id, index) => id !== merged[index])
      ) {
        order.delete(0, order.length);
        order.push(merged);
        touched = true;
      }
    }
    return touched;
  }

  if (isPlainObject(next) && current instanceof Y.Map && !isListMap(current)) {
    return applyMapDelta(current as Y.Map<unknown>, next, isPlainObject(previous) ? previous : {}, itemOf);
  }

  if (typeof next === "string" && isCollaborativeTextField(key, parentItemOf)) {
    return applyTextDelta(parent, key, current, next, previous);
  }

  const arrayContext = childArrayContext(key, parentItemOf);
  if (current instanceof Y.Array && applyArrayInPlace(current, next, previous, key, arrayContext)) return true;

  // Leaf (or a container whose SHAPE changed): write it whole. This is a real
  // authored change, so overwriting the peer's value at the same path is the
  // intended last-writer-wins.
  const existing = yToJson(current);
  if (current !== undefined && jsonEquals(existing, next)) return false;
  parent.set(key, toYValue(next, key, itemOf ?? arrayContext));
  if (current === undefined && Array.isArray(next)) noteKeyedListCreation(parent, key);
  return true;
}

/**
 * The author changed the map `childMap` (an entry of the keyed list
 * `itemOf`, or a table cell) from `prevObject` to `next`: only what changed
 * is written, a slide object's or a cell's words with their formatting.
 */
function applyMapDelta(
  childMap: Y.Map<unknown>,
  next: Record<string, JsonValue>,
  prevObject: Record<string, JsonValue>,
  itemOf: string | undefined,
): boolean {
  let touched = false;
  // A flagged label is one text from the shape's creation on: no label is
  // its empty text, written and emptied by splices (TRIAGE 51). Its Y.Text
  // gone (a writer of the older model deleted it), it is written as before.
  if (itemOf === "blocks" && childMap.get(COLLABORATIVE_TEXT_KEY) instanceof Y.Text && absentTextFlagged(childMap)) {
    if (next[COLLABORATIVE_TEXT_KEY] === undefined) next = { ...next, [COLLABORATIVE_TEXT_KEY]: "" };
    if (prevObject[COLLABORATIVE_TEXT_KEY] === undefined) prevObject = { ...prevObject, [COLLABORATIVE_TEXT_KEY]: "" };
  }
  // A slide object's words and their formatting are written together.
  const collaborative = itemOf !== undefined && COLLABORATIVE_TEXT_LISTS.has(itemOf);
  const formattedChanged =
    collaborative &&
    [COLLABORATIVE_TEXT_KEY, RUNS_KEY, PARAGRAPHS_KEY].some((field) => !jsonEquals(next[field] ?? null, prevObject[field] ?? null));
  const heldKind = formatKindOf(childMap);
  const formatted = formattedChanged ? applyFormattedText(childMap, next, prevObject) : null;
  if (formatted?.touched) touched = true;
  if (formattedChanged && formatted === null && dropFormatting(childMap)) touched = true;
  // Formatting the text held until now is a value again (unchanged by the
  // author, so the loop below would not write it).
  const released = formattedChanged && heldKind && ownedKey(heldKind) !== formatted?.owned ? ownedKey(heldKind) : null;
  if (released && hasJsonProperty(next, released) && next[released] !== undefined) {
    childMap.set(released, toYValue(next[released], released));
    touched = true;
  }
  for (const childKey of Object.keys(prevObject)) {
    if (hasJsonProperty(prevObject, childKey) && !hasJsonProperty(next, childKey) && childMap.has(childKey)) {
      childMap.delete(childKey);
      touched = true;
    }
  }
  for (const [childKey, childValue] of Object.entries(next)) {
    if (childValue === undefined) continue;
    if (
      childKey in prevObject &&
      jsonEquals(childValue, prevObject[childKey])
    ) {
      continue;
    }
    if (formatted !== null && (childKey === formatted.owned || childKey === COLLABORATIVE_TEXT_KEY)) continue;
    if (childKey === released) continue;
    if (
      applyJsonDeltaEntry(
        childMap,
        childKey,
        childValue,
        prevObject[childKey],
        undefined,
        itemOf,
      )
    ) {
      touched = true;
    }
  }
  return touched;
}















function applyArrayInPlace(
  current: Y.Array<unknown>,
  next: JsonValue,
  previous: JsonValue | undefined,
  key: string,
  context?: string,
): boolean {
  if (!Array.isArray(next) || !Array.isArray(previous) || next.length !== previous.length ||
      current.length !== previous.length || keyedListIds(next, key)) return false;
  const changed: number[] = [];
  for (let index = 0; index < next.length; index += 1) {
    if (!jsonEquals(next[index], previous[index])) changed.push(index);
  }
  if (changed.length === 0) return false;
  // An entry registered to be written whole (`whole-value-paths`, a pattern ending at an index): the array is
  // written whole by the caller, last writer wins over it -- replaced on its own the entry would be deleted and
  // inserted again, and two members doing that at once would leave both.
  if (mayBeWholeValueIndex() && changesWholeValueEntry(current, next, previous, changed)) return false;
  const entryOf = arrayEntryContext(context);
  // Every entry about to be written must still be what the author changed.
  // A table's rows and cells are merged instead (a peer typing in the same
  // cell, or another cell of the row): a row needs only to still be a row of
  // as many cells, a cell a map, and each is written by its own changes.
  for (const index of changed) {
    const entry = current.get(index);
    if (context === TABLE_ROWS) {
      if (!(entry instanceof Y.Array) || !Array.isArray(previous[index]) ||
          entry.length !== (previous[index] as JsonValue[]).length) return false;
      continue;
    }
    if (context === TABLE_ROW) {
      if (!(entry instanceof Y.Map) || isListMap(entry) || !isPlainObject(previous[index]) ||
          !isPlainObject(next[index])) return false;
      continue;
    }
    if (!jsonEquals(yToJson(entry), previous[index])) return false;
  }
  for (const index of changed) {
    const entry = current.get(index);
    const after = next[index], before = previous[index];
    if (context === TABLE_ROW && entry instanceof Y.Map) {
      applyMapDelta(entry, after as Record<string, JsonValue>, before as Record<string, JsonValue>, TABLE_CELL);
      continue;
    }
    // A plain map (not a keyed list, not a text with its formatting encoded,
    // whose keys are written only through their own paths).
    if (isPlainObject(after) && isPlainObject(before) && entry instanceof Y.Map &&
        entry.get(LIST_MARKER) !== true && !entry.has(FORMAT_MARKER)) {
      const map = entry as Y.Map<unknown>;
      for (const childKey of Object.keys(before)) {
        if (hasJsonProperty(before, childKey) && !hasJsonProperty(after, childKey) && map.has(childKey)) map.delete(childKey);
      }
      for (const [childKey, childValue] of Object.entries(after)) {
        if (childValue === undefined) continue;
        if (childKey in before && jsonEquals(childValue, before[childKey])) continue;
        applyJsonDeltaEntry(map, childKey, childValue, before[childKey]);
      }
      continue;
    }
    if (Array.isArray(after) && entry instanceof Y.Array && applyArrayInPlace(entry, after, before, key, entryOf)) continue;
    current.delete(index, 1);
    current.insert(index, [toYValue(after, undefined, entryOf)]);
  }
  return true;
}

/** Whether a changed entry of `current` -- or of a plain array inside it, written in place with it -- is a value
 *  registered to be written whole. */
function changesWholeValueEntry(current: Y.Array<unknown>, next: JsonValue[], previous: JsonValue[], changed: readonly number[], path?: string[]): boolean {
  const at = path ?? jsonPathOf(current);
  for (const index of changed) {
    if (isWholeValuePath([...at, String(index)])) return true;
    const after = next[index], before = previous[index], entry = current.get(index);
    if (Array.isArray(after) && Array.isArray(before) && entry instanceof Y.Array && after.length === before.length) {
      const inner: number[] = [];
      for (let child = 0; child < after.length; child += 1) if (!jsonEquals(after[child], before[child])) inner.push(child);
      if (changesWholeValueEntry(entry, after, before, inner, [...at, String(index)])) return true;
    }
  }
  return false;
}

/**
 * The author changed a collaborative text from `previous` to `next`. Only
 * their own splice is written; characters a peer typed meanwhile — already in
 * the room's text but not in `previous` — stay where the peer put them.
 */
function applyTextDelta(
  parent: Y.Map<unknown>,
  key: string,
  current: unknown,
  next: string,
  previous: JsonValue | undefined,
): boolean {
  if (current instanceof Y.Text) {
    const room = current.toString();
    const edit = exactTextEdits?.get(current);
    if (room === next) {
      // The editor's text is the room's: every character of it was drawn.
      undrawnTextItems?.drawn(current);
      return false;
    }
    if (edit?.strict && ownTextEdit(edit, next)) {
      // Placed by its words (TRIAGE 49): each splice where it stands over a
      // collaborator's change since its base, or nothing at all.
      const typed = edit.splices ?? [edit];
      const moved = rebaseTextSplices(edit.base, typed, room);
      if (moved) {
        undrawnTextItems?.drawn(current);
        return writeSplices(current, moved, spliceTargets(typed));
      }
      ambiguousTextHandler?.({ room, mine: next, base: edit.base });
      strictTextRefusals += 1;
      return false;
    }
    if (edit && room === previous && validTextEdit(edit, previous, next)) {
      // Typed on the room's very text: the editor had drawn all of it.
      undrawnTextItems?.drawn(current);
      const splices = edit.splices ?? [edit];
      return writeSplices(current, splices, spliceTargets(splices));
    }
    // The author typed on a text a peer's characters had not reached yet
    // (the room's base moved on to them first): only the author's own edit
    // is written, where they typed it. Measured from the room's base, the
    // author's text read as the peer's characters deleted -- the text box
    // was rewritten whole, and two windows doing it at once wrote it twice
    
    const typedOn = staleEditBase(edit, previous, next);
    if (edit && typedOn !== null) {
      // Each place the keys went, moved over the peer's change.
      const typed = edit.splices ?? [edit];
      const moved = typed.map((splice) => rebaseTextEdit({ base: edit.base, ...splice }, room));
      if (moved.every((splice): splice is TextSplice => splice !== null)) return writeSplices(current, moved, spliceTargets(typed));
      const rebased = mergeText3(typedOn, next, room);
      if (rebased === null || spliceIsGuess(room, rebased)) {
        if (ambiguousTextHandler?.({ room, mine: next, base: typedOn }) === "mine") return spliceYText(current, next);
        return false;
      }
      return spliceYTextKeepingUndrawn(current, rebased);
    }
    // Without a text base (the author added the field) there is no splice
    // to rebase: the author's value is written, as for any other leaf.
    const merged = typeof previous !== "string" || room === previous
      ? next
      : mergeText3(previous, next, room);
    // Merged with a collaborator's change and written as the one splice
    // between the room's words and these, with no place known for it: where
    // its letters meet the same letters around them, the comparison guesses
    // which they follow (TRIAGE 47). Over the room's very words (nobody
    // changed them since) the splice puts this member's own letters among
    // their own: written, as a key would be ("Hel" -> "Hell").
    if (merged === null || (room !== previous && spliceIsGuess(room, merged))) {
      // Placed by a guess, a word could be cut in two (TRIAGE 47): the room's
      // text stays as it is, and the writer is told.
      if (ambiguousTextHandler?.({ room, mine: next, base: previous as string }) === "mine") return spliceYText(current, next);
      return false;
    }
    return spliceYTextKeepingUndrawn(current, merged);
  }
  // A legacy room still holds the string as a scalar: upgrade it in place on
  // this first change. A peer's write that already arrived is merged in; one
  // still in flight is a scalar write racing this Y.Text, and the map key
  // keeps only one of them — a one-time last-writer-wins per legacy text box,
  // after which every edit is a character splice.
  const merged = typeof current === "string" && typeof previous === "string" && current !== previous
    ? mergeText3(previous, next, current)
    : next;
  if (merged === null) {
    // Upgraded with the room's words; the writer's change is told, not guessed.
    const choice = ambiguousTextHandler?.({ room: current as string, mine: next, base: previous as string });
    parent.set(key, new Y.Text(choice === "mine" ? next : current as string));
    return true;
  }
  const created = new Y.Text(merged);
  if (current === undefined) noteTextCreation(parent, created);
  parent.set(key, created);
  return true;
}
