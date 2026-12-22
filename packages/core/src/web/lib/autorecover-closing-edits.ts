/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** One block the reader changed or made: as the tab last held it, the block
 * before it (its place), and as it was before those changes (`made`: it was
 * not there before them; neither: it was, in a form that could not be read). */
export interface ClosingEditBlock {
  readonly block: unknown;
  readonly after: string | null;
  readonly base?: unknown;
  readonly made?: true;
}
/** A block the reader took out, as it was before. */
export interface ClosingEditRemoved {
  readonly id: string;
  readonly base: unknown;
}
export interface ClosingEditsRead {
  readonly blocks: readonly ClosingEditBlock[];
  readonly removed: readonly ClosingEditRemoved[];
}

/** What an editor answers the store with (noteAutoRecoverClosingEditsSource). */
export interface ClosingEditsSource {
  /** The blocks changed since the last stored copy (none: both lists empty);
   * null when they cannot be said by block (the closing copy is then written
   * as before; `unsure`: because of a block of this kind, counted). `current`:
   * the page's body as just read for its copy, when the asker has it (not
   * read a second time). */
  read(current?: unknown): ClosingEditsRead | { readonly unsure: string } | null;
  /** The page is being read for a copy: what was changed before now is in it. */
  cut(): unknown;
  /** The copy read at `token` is stored. */
  stored(token: unknown): void;
  /** The server holds the page as this tab does. */
  clear(): void;
}

export function blockIdOf(block: unknown): string | null {
  const id = (block as { attrs?: { block_id?: unknown } } | null)?.attrs?.block_id;
  return typeof id === "string" && id ? id : null;
}

/**
 * Which blocks the reader's own changes touched since the page's last stored
 * copy, and each as it was before the first of them (`N`: whatever the editor
 * holds a block as; a block the layout cut in pieces is several). The copies
 * are read while typing goes on, so "since the last stored copy" is kept by
 * reading: `cut` when a copy is read, `stored` when that copy is kept. A
 * block changed before and after a reading keeps, once that copy is stored,
 * the form it had at the reading (taken at its first change after it).
 */
export class EditedBlocksTracker<N> {
  private readonly touches = new Map<string, number>();
  private readonly bases = new Map<string, Array<{ cut: number; nodes: readonly N[] | null }>>();
  private seq = 0;
  private cuts = 0;
  /** When a change last touched a block that cannot be named (no id, a
   * piece of a block the layout cut that does not say which), and its kind;
   * null: none since the last stored copy. The blocks cannot be said then. */
  private unnamedAt: number | null = null;
  private unnamedKind: string | null = null;

  /** A change of the reader's own touched these blocks; `before(id)` is the
   * block as it was before the change (null: it was not there). */
  touch(ids: Iterable<string | null>, before: (id: string) => readonly N[] | null, unsure: string | null = null): void {
    this.seq += 1;
    if (unsure !== null) {
      this.unnamedAt = this.seq;
      this.unnamedKind = unsure;
    }
    for (const id of ids) {
      if (id === null) {
        this.unnamedAt = this.seq;
        this.unnamedKind ??= "unnamed";
        continue;
      }
      let kept = this.bases.get(id);
      if (!kept) {
        kept = [];
        this.bases.set(id, kept);
      }
      if (!kept.length || kept[kept.length - 1].cut < this.cuts) {
        let nodes: readonly N[] | null = null;
        try {
          nodes = before(id);
        } catch {
          nodes = null;
        }
        kept.push({ cut: this.cuts, nodes: nodes && nodes.length ? nodes : null });
      }
      this.touches.set(id, this.seq);
    }
  }

  cut(): { seq: number; cut: number } {
    this.cuts += 1;
    return { seq: this.seq, cut: this.cuts };
  }

  stored(token: unknown): void {
    const at = token as { seq?: unknown; cut?: unknown } | null;
    if (!at || typeof at.seq !== "number" || typeof at.cut !== "number") return;
    for (const [id, last] of [...this.touches]) {
      if (last <= at.seq) {
        this.touches.delete(id);
        this.bases.delete(id);
        continue;
      }
      const kept = (this.bases.get(id) ?? []).filter((base) => base.cut >= (at.cut as number));
      if (kept.length) this.bases.set(id, kept);
    }
    if (this.unnamedAt !== null && this.unnamedAt <= at.seq) {
      this.unnamedAt = null;
      this.unnamedKind = null;
    }
  }

  clear(): void {
    this.touches.clear();
    this.bases.clear();
    this.unnamedAt = null;
    this.unnamedKind = null;
  }

  get size(): number { return this.touches.size; }
  /** The kind of a touched block that could not be named (closingEditsOf is
   * not to be trusted with the others then); null when every one was. */
  get unsure(): string | null { return this.unnamedAt === null ? null : this.unnamedKind ?? "unnamed"; }

  /** Each block touched, and as it was before (null: it was not there). */
  edited(): Array<{ id: string; base: readonly N[] | null }> {
    return [...this.touches.keys()].map((id) => ({ id, base: this.bases.get(id)?.[0]?.nodes ?? null }));
  }
}

/** A document node as ProseMirror holds it, as far as this module reads it. */
export interface EditedNode {
  readonly type: { readonly name: string };
  readonly attrs: Readonly<Record<string, unknown>>;
  readonly childCount: number;
  child(index: number): EditedNode;
}

function blocksUnder(node: EditedNode, from: number, to: number, pageType: string, out: EditedNode[]): void {
  for (let index = from; index < to; index += 1) {
    const child = node.child(index);
    if (child.type.name === pageType) blocksUnder(child, 0, child.childCount, pageType, out);
    else out.push(child);
  }
}

/** The children of the document (its sheets, or its blocks) one change did
 * not share with the document before: [start, endBefore) of `before`,
 * [start, endAfter) of `after`. */
function changedRange(before: EditedNode, after: EditedNode): { start: number; endBefore: number; endAfter: number } {
  let start = 0;
  let endBefore = before.childCount;
  let endAfter = after.childCount;
  while (start < endBefore && start < endAfter && before.child(start) === after.child(start)) start += 1;
  while (endBefore > start && endAfter > start && before.child(endBefore - 1) === after.child(endAfter - 1)) {
    endBefore -= 1;
    endAfter -= 1;
  }
  return { start, endBefore, endAfter };
}

/**
 * The blocks one change left other than they were: `before` and `after` are
 * the document either side of it (its sheets, each holding blocks, or the
 * blocks themselves). A document shares every node a change did not touch
 * with the one before, so the blocks that are not the same object are the
 * change's -- wherever the layout then moved the others.
 */
export function editedBlockNodes(before: EditedNode, after: EditedNode, pageType: string): { before: EditedNode[]; after: EditedNode[] } {
  const { start, endBefore, endAfter } = changedRange(before, after);
  const was: EditedNode[] = [];
  const now: EditedNode[] = [];
  blocksUnder(before, start, endBefore, pageType, was);
  blocksUnder(after, start, endAfter, pageType, now);
  const nowSet = new Set(now);
  const wasSet = new Set(was);
  return { before: was.filter((node) => !nowSet.has(node)), after: now.filter((node) => !wasSet.has(node)) };
}

/** Every block node of the document, in order (its sheets opened). */
export function documentBlockNodes(doc: EditedNode, pageType: string): EditedNode[] {
  const all: EditedNode[] = [];
  blocksUnder(doc, 0, doc.childCount, pageType, all);
  return all;
}

// The layout's own attributes on a piece of a block it cut across sheets
// (never stored: every save joins the pieces again). Named here as written
// by paged/paginationProjectionKeys (SPLIT_*), paged/tablePagination
// (TABLE_FRAGMENT_ID_ATTR) and paged/atomRowSlices (ROW_SLICE_START_ATTR);
// autorecover-closing-edits.test holds them to those.
export const PIECE_CONTINUES = "pageSplitContinues";
export const PIECE_CONTINUATION = "pageSplitContinuation";
export const PIECE_OF = "pageSplitPieceOf";
export const TABLE_FRAGMENT = "pageTableFragmentId";
export const ROW_SLICE_START = "noteSliceStart";
/** The notes' list: drawn in slices at the foot of each sheet, stored once. */
export const NOTES_LIST = "footnoteList";
/** The blocks that are several blocks' holder and are cut between their children. */
const CUT_CONTAINERS: ReadonlySet<string> = new Set(["bulletList", "orderedList", "taskList", "blockquote", "callout"]);
/** The text blocks the page edge cuts between their lines. */
const CUT_TEXT_BLOCKS: ReadonlySet<string> = new Set(["paragraph", "heading", "codeBlock"]);

/** Whether the layout holds this node as a piece of a block (or may: any of
 * its own attributes set): which block is then a matter of where it stands. */
export function isLayoutPiece(node: EditedNode): boolean {
  const attrs = node.attrs;
  if (node.type.name === NOTES_LIST) return true;
  if (attrs[PIECE_CONTINUES] === true || attrs[PIECE_CONTINUATION] === true || typeof attrs[PIECE_OF] === "string") return true;
  if (typeof attrs[TABLE_FRAGMENT] === "string") return true;
  const slice = attrs[ROW_SLICE_START];
  return typeof slice === "number" && slice > 0;
}

/** The block a node is saved as (`id`), or why that cannot be said (`unsure`: its kind). */
export interface BlockRoot { readonly id: string | null; readonly unsure: string | null }

/**
 * The block each node of the document is saved as: itself, or -- a piece of
 * a block the layout cut across sheets -- the block its pieces are joined
 * into at every save, named as the joining names it (the first piece's id):
 * a table's fragments by the fragment id they share (tablePagination
 * mergeTableContinuationsJson), a paragraph's, heading's, code block's, list's,
 * quote's or callout's continuation by the block before it of its kind
 * (blockSplitting mergeSplitContinuationsJson, containerSplitting
 * mergeContainerContinuationsJson), a later copy of a generated list by the
 * copy before it (atomRowSliceExtension: the first copy keeps the list's id).
 * A notes list, a piece that follows nothing of its kind, a piece of a kind
 * the layout does not cut (none today) and a node with no id are not named:
 * `unsure`, by kind. `from`/`to`: only the document's children in that range
 * (a piece whose block began before `from` is then named as its own).
 */
export function blockRoots(doc: EditedNode, pageType: string, from = 0, to = doc.childCount): Map<EditedNode, BlockRoot> {
  const roots = new Map<EditedNode, BlockRoot>();
  const tables = new Map<string, BlockRoot>();
  let previous: { type: string; root: BlockRoot } | null = null;
  const nodes: EditedNode[] = [];
  blocksUnder(doc, from, to, pageType, nodes);
  for (const node of nodes) {
    const attrs = node.attrs;
    const type = node.type.name;
    const own = blockIdOf(node);
    let root: BlockRoot = own === null ? { id: null, unsure: type } : { id: own, unsure: null };
    const fragment = attrs[TABLE_FRAGMENT];
    const slice = attrs[ROW_SLICE_START];
    if (type === NOTES_LIST) root = { id: null, unsure: type };
    else if (typeof slice === "number" && slice > 0) {
      // A later copy of a generated list (or an answer card) the layout drew
      // on the next sheet: the copy before it of its kind is the list, whose
      // first copy keeps the id a save stores (atomRowSliceExtension). One
      // that follows none cannot be named.
      root = previous && previous.type === type ? previous.root : { id: null, unsure: type };
    } else if (type === "table" && typeof fragment === "string") {
      const first = tables.get(fragment);
      if (first) root = first;
      else tables.set(fragment, root);
    } else if (attrs[PIECE_CONTINUATION] === true || typeof attrs[PIECE_OF] === "string") {
      // Joined into the block before it of its kind, as the save joins it; a
      // piece that follows none stands as a block of its own.
      if (!CUT_CONTAINERS.has(type) && !CUT_TEXT_BLOCKS.has(type)) root = { id: null, unsure: type };
      else if (previous && previous.type === type &&
          (attrs[PIECE_CONTINUATION] === true || (CUT_TEXT_BLOCKS.has(type) && attrs[PIECE_OF] === previous.root.id))) {
        root = previous.root;
      }
    }
    roots.set(node, root);
    previous = { type, root };
  }
  return roots;
}

/**
 * The blocks one change of the reader's touched, by the id each is saved as
 * (editedBlockNodes, then blockRoots for a piece of a block the layout cut
 * across sheets -- a table's fragment holding the row or the cell's
 * paragraph typed into is the table), what each was before the change
 * (`baseOf`: the node it was, or every piece the layout held it in; null:
 * not there), and the kind of a block touched that cannot be named
 * (`unsure`; a null among `ids` is such a block). Run on every keystroke:
 * only the sheets the change and its pieces' blocks span are read (a 31,000
 * block document read whole took 17-128 ms a key).
 */
export function changeTouches(before: EditedNode, after: EditedNode, pageType: string):
  { ids: Set<string | null>; unsure: string | null; baseOf: (id: string) => EditedNode[] | null } {
  const range = changedRange(before, after);
  const changed = editedBlockNodes(before, after, pageType);
  // Only the sheets the touched blocks run over are read. A sheet opening
  // with a piece holds the rest of a block begun on the sheet before (its
  // last block, or -- a sheet holding nothing but that piece -- further
  // back); the pieces after the change run on while the next sheet opens
  // with one.
  const opensWithPiece = (doc: EditedNode, index: number): boolean => {
    const child = doc.child(index);
    if (child.type.name !== pageType) return isLayoutPiece(child);
    return child.childCount > 0 && isLayoutPiece(child.child(0));
  };
  const onlyThePiece = (doc: EditedNode, index: number): boolean => {
    const child = doc.child(index);
    return child.type.name !== pageType || child.childCount === 1;
  };
  const fromOf = (doc: EditedNode, start: number): number => {
    let from = Math.min(start, doc.childCount - 1);
    while (from > 0 && opensWithPiece(doc, from)) {
      from -= 1;
      if (!(opensWithPiece(doc, from) && onlyThePiece(doc, from))) break;
    }
    return Math.max(0, from);
  };
  const toOf = (doc: EditedNode, end: number): number => {
    let to = end;
    while (to < doc.childCount && opensWithPiece(doc, to)) {
      const single = onlyThePiece(doc, to);
      to += 1;
      if (!single) break;
    }
    return to;
  };
  let rootsBefore: Map<EditedNode, BlockRoot> | null = null;
  let rootsAfter: Map<EditedNode, BlockRoot> | null = null;
  const beforeRoots = () => (rootsBefore ??= blockRoots(before, pageType, fromOf(before, range.start), toOf(before, range.endBefore)));
  const rootOf = (node: EditedNode, was: boolean): BlockRoot => {
    if (!isLayoutPiece(node)) {
      const id = blockIdOf(node);
      return { id, unsure: id === null ? node.type.name : null };
    }
    const roots = was ? beforeRoots() : (rootsAfter ??= blockRoots(after, pageType, fromOf(after, range.start), range.endAfter));
    return roots.get(node) ?? { id: null, unsure: node.type.name };
  };
  const ids = new Set<string | null>();
  const pieces = new Set<string>();
  const wasWhole = new Map<string, EditedNode[]>();
  let unsure: string | null = null;
  for (const [nodes, was] of [[changed.before, true], [changed.after, false]] as const) {
    for (const node of nodes) {
      const root = rootOf(node, was);
      unsure ??= root.unsure;
      ids.add(root.id);
      if (root.id === null) continue;
      if (isLayoutPiece(node)) pieces.add(root.id);
      else if (was) wasWhole.set(root.id, [...(wasWhole.get(root.id) ?? []), node]);
    }
  }
  let piecesBefore: Map<string, EditedNode[]> | null = null;
  const baseOf = (id: string): EditedNode[] | null => {
    if (!pieces.has(id)) return wasWhole.get(id) ?? null;
    if (!piecesBefore) {
      const roots = beforeRoots();
      piecesBefore = new Map();
      for (const [node, root] of roots) {
        if (root.id === null || !pieces.has(root.id)) continue;
        const held = piecesBefore.get(root.id);
        if (held) held.push(node);
        else piecesBefore.set(root.id, [node]);
      }
    }
    return piecesBefore.get(id) ?? null;
  };
  return { ids, unsure, baseOf };
}

/** Every piece of the blocks named, in the document's order (`idOf`: the
 * block a node is, or is a piece of). */
export function blockNodesById(doc: EditedNode, ids: ReadonlySet<string>, pageType: string,
  idOf: (node: EditedNode) => string | null = blockIdOf): Map<string, EditedNode[]> {
  const found = new Map<string, EditedNode[]>();
  const all: EditedNode[] = [];
  blocksUnder(doc, 0, doc.childCount, pageType, all);
  for (const node of all) {
    const id = idOf(node);
    if (id === null || !ids.has(id)) continue;
    const pieces = found.get(id);
    if (pieces) pieces.push(node);
    else found.set(id, [node]);
  }
  return found;
}

export type SameBlock = (left: unknown, right: unknown) => boolean;

/**
 * The record a closing tab keeps: of the blocks its reader's changes touched
 * (`edited`: each id and the block as it was before -- null: not there then;
 * undefined: not known), those that now read otherwise, each with the block
 * before it, and those that are gone. Null when none is left to say.
 */
export function closingEditsOf(
  current: readonly unknown[],
  edited: ReadonlyMap<string, unknown | null | undefined>,
  same: SameBlock,
): ClosingEditsRead | null {
  const blocks: ClosingEditBlock[] = [];
  const seen = new Set<string>();
  let previous: string | null = null;
  for (const block of current) {
    const id = blockIdOf(block);
    if (id === null) continue;
    if (edited.has(id) && !seen.has(id)) {
      seen.add(id);
      const base = edited.get(id);
      if (base === null) blocks.push({ block, after: previous, made: true });
      else if (base === undefined) blocks.push({ block, after: previous });
      else if (!same(block, base)) blocks.push({ block, after: previous, base });
    }
    previous = id;
  }
  const removed: ClosingEditRemoved[] = [];
  for (const [id, base] of edited) {
    if (!seen.has(id) && base !== null && base !== undefined) removed.push({ id, base });
  }
  return blocks.length || removed.length ? { blocks, removed } : null;
}

/** A record read back, or null when it is not one. */
export function closingEditsFrom(value: unknown): ClosingEditsRead | null {
  const record = value as { blocks?: unknown; removed?: unknown } | null;
  if (!record || !Array.isArray(record.blocks) || !Array.isArray(record.removed)) return null;
  const blocks: ClosingEditBlock[] = [];
  for (const item of record.blocks as Array<Partial<ClosingEditBlock> | null>) {
    if (!item || blockIdOf(item.block) === null || (item.after !== null && typeof item.after !== "string")) return null;
    const base = item.base !== undefined && item.base !== null ? item.base : undefined;
    blocks.push({ block: item.block, after: item.after, ...(base !== undefined ? { base } : item.made === true ? { made: true as const } : {}) });
  }
  const removed: ClosingEditRemoved[] = [];
  for (const item of record.removed as Array<Partial<ClosingEditRemoved> | null>) {
    if (!item || typeof item.id !== "string" || !item.base || typeof item.base !== "object") return null;
    removed.push({ id: item.id, base: item.base });
  }
  return blocks.length || removed.length ? { blocks, removed } : null;
}

export type ClosingEditsPlan =
  /** The view holds every block as the tab left it. */
  | { readonly kind: "held" }
  /** The edits go in: `content` merged against `base` (both partial: the
   * blocks named and the block before each), `removes` taken out, `makes`
   * put in where they followed. */
  | { readonly kind: "apply"; readonly content: { type: "doc"; content: unknown[] }; readonly base: { type: "doc"; content: unknown[] };
      readonly removes: readonly string[]; readonly makes: readonly string[] }
  /** A block (or the block a new one follows) is not in a view that does not
   * hold the whole page yet: asked again once it does. */
  | { readonly kind: "waits"; readonly missing: readonly string[] }
  /** A block reads otherwise than the tab left it and than it was before the
   * tab's edits (changed elsewhere), or is not in the page any more. Nothing
   * is put in; the edits are offered. */
  | { readonly kind: "conflict"; readonly why: "block-changed" | "removed-changed" | "block-gone" };

/**
 * How a closed tab's edits go into the view its page opened on. A block goes
 * in only where the view holds it as it was before the edits (`base`), or as
 * that with only words of this record's typed into it since (the tab's own
 * keys, which reached the page another way): never over a block that reads
 * otherwise. `grown(older, newer)`: newer is older with words typed in only.
 * `whole`: the view holds the whole page (every part of one held as parts);
 * until it does, a block it lacks may only not be read in yet.
 */
export function planClosingEdits(view: readonly unknown[], edits: ClosingEditsRead, same: SameBlock, grown: SameBlock,
  whole: boolean): ClosingEditsPlan {
  const held = new Map<string, unknown>();
  for (const block of view) {
    const id = blockIdOf(block);
    if (id !== null && !held.has(id)) held.set(id, block);
  }
  const missing: string[] = [];
  let conflict: "block-changed" | "removed-changed" | "block-gone" | null = null;
  const content: unknown[] = [];
  const base: unknown[] = [];
  const pushed = new Set<string>();
  const made = new Set<string>();
  let changes = 0;
  for (const edit of edits.blocks) {
    const id = blockIdOf(edit.block);
    if (id === null) continue;
    const shown = held.get(id);
    if (shown !== undefined) {
      const takes = same(shown, edit.block) ? false
        : edit.base !== undefined
          ? same(shown, edit.base) || (grown(edit.base, shown) && grown(shown, edit.block))
          : grown(shown, edit.block);
      if (!takes && !same(shown, edit.block)) {
        conflict ??= "block-changed";
        continue;
      }
      // Against the view's own block: what goes in is this record's block, whole.
      content.push(takes ? edit.block : shown);
      base.push(shown);
      pushed.add(id);
      if (takes) changes += 1;
      continue;
    }
    if (edit.made !== true) {
      // It was in the page before the edits and the view does not hold it.
      missing.push(id);
      continue;
    }
    // Made by the edits: it goes after the block that was before it.
    if (edit.after !== null && !made.has(edit.after)) {
      const anchor = held.get(edit.after);
      if (anchor === undefined) {
        missing.push(edit.after);
        continue;
      }
      if (!pushed.has(edit.after)) {
        content.push(anchor);
        base.push(anchor);
        pushed.add(edit.after);
      }
    }
    content.push(edit.block);
    made.add(id);
    pushed.add(id);
    changes += 1;
  }
  const removes: string[] = [];
  for (const gone of edits.removed) {
    const shown = held.get(gone.id);
    if (shown === undefined) {
      // Gone from the whole page already; from a view still reading its parts in, not known.
      if (!whole) missing.push(gone.id);
      continue;
    }
    if (!same(shown, gone.base)) {
      conflict ??= "removed-changed";
      continue;
    }
    base.push(shown);
    removes.push(gone.id);
    changes += 1;
  }
  if (conflict) return { kind: "conflict", why: conflict };
  if (missing.length) return whole ? { kind: "conflict", why: "block-gone" } : { kind: "waits", missing };
  if (!changes) return { kind: "held" };
  return { kind: "apply", content: { type: "doc", content }, base: { type: "doc", content: base }, removes, makes: [...made] };
}

/** A stored copy's blocks with a closing tab's edits laid on them: what is
 * offered when the copy is (never merged unasked). A block the copy does not
 * hold goes after the block it followed, or last. */
export function closingEditsOnto(blocks: readonly unknown[], edits: ClosingEditsRead): unknown[] {
  const gone = new Set(edits.removed.map((item) => item.id));
  const out = blocks.filter((block) => {
    const id = blockIdOf(block);
    return id === null || !gone.has(id);
  });
  for (const edit of edits.blocks) {
    const id = blockIdOf(edit.block);
    const at = out.findIndex((block) => blockIdOf(block) === id);
    if (at >= 0) {
      out[at] = edit.block;
      continue;
    }
    const anchor = edit.after === null ? -1 : out.findIndex((block) => blockIdOf(block) === edit.after);
    if (edit.after === null || anchor >= 0) out.splice(anchor + 1, 0, edit.block);
    else out.push(edit.block);
  }
  return out;
}

/** The edits alone as a copy to offer: the blocks (each new one after the
 * view's block it followed, when the view holds it) and what they were made on. */
export function closingEditsAsCopy(edits: ClosingEditsRead, view: readonly unknown[]):
  { content: { type: "doc"; content: unknown[] }; base: { type: "doc"; content: unknown[] } } {
  const held = new Map<string, unknown>();
  for (const block of view) {
    const id = blockIdOf(block);
    if (id !== null && !held.has(id)) held.set(id, block);
  }
  const content: unknown[] = [];
  const base: unknown[] = [];
  const named = new Set(edits.blocks.map((edit) => blockIdOf(edit.block)));
  const pushed = new Set<string>();
  for (const edit of edits.blocks) {
    // A block the view holds is found by its id; one it does not goes after the block it followed.
    const id = blockIdOf(edit.block);
    const placed = id !== null && held.has(id);
    const anchor = !placed && edit.after !== null && !named.has(edit.after) && !pushed.has(edit.after) ? held.get(edit.after) : undefined;
    if (anchor !== undefined && edit.after !== null) {
      content.push(anchor);
      base.push(anchor);
      pushed.add(edit.after);
    }
    content.push(edit.block);
    if (edit.base !== undefined) base.push(edit.base);
  }
  for (const gone of edits.removed) base.push(gone.base);
  return { content: { type: "doc", content }, base: { type: "doc", content: base } };
}




















export function partsCopyEdits(copy: readonly unknown[], base: readonly unknown[], view: readonly unknown[],
  same: SameBlock): ClosingEditsRead | null {
  const was = new Map<string, unknown>();
  for (const block of base) {
    const id = blockIdOf(block);
    if (id === null) return null;
    if (!was.has(id)) was.set(id, block);
  }
  const viewAt = new Map<string, number>();
  view.forEach((block, at) => {
    const id = blockIdOf(block);
    if (id !== null && !viewAt.has(id)) viewAt.set(id, at);
  });
  // The body's place in the copy: up to its last block the base holds.
  let bodyEnd = -1;
  copy.forEach((block, at) => {
    const id = blockIdOf(block);
    if (id !== null && was.has(id)) bodyEnd = at;
  });
  const blocks: ClosingEditBlock[] = [];
  const held = new Set<string>();
  let previous: string | null = null;
  let first = Infinity;
  let last = -1;
  for (let at = 0; at < copy.length; at += 1) {
    const block = copy[at];
    const id = blockIdOf(block);
    if (id === null) return null;
    held.add(id);
    const before = was.get(id);
    if (before !== undefined) {
      if (!same(block, before)) blocks.push({ block, after: previous, base: before });
    } else if (at < bodyEnd) {
      blocks.push({ block, after: previous, made: true });
    } else {
      const shown = viewAt.get(id);
      if (shown === undefined || !same(view[shown], block)) return null;
      first = Math.min(first, shown);
      last = Math.max(last, shown);
    }
    previous = id;
  }
  for (let at = first; at <= last; at += 1) {
    const id = blockIdOf(view[at]);
    if (id !== null && !held.has(id)) return null;
  }
  const removed: ClosingEditRemoved[] = [];
  for (const [id, block] of was) if (!held.has(id)) removed.push({ id, base: block });
  return { blocks, removed };
}

/** `edits` with what was changed after them (a closing tab's edits after the
 * copy they are of) laid on: a block changed again keeps what it was before
 * the first (or that it was made), a block made and then taken out is not
 * said at all. */
export function withLaterEdits(edits: ClosingEditsRead, later: ClosingEditsRead | null | undefined): ClosingEditsRead {
  if (!later) return edits;
  const blocks = [...edits.blocks];
  const removed = [...edits.removed];
  const at = (id: string | null) => blocks.findIndex((item) => blockIdOf(item.block) === id);
  for (const edit of later.blocks) {
    const index = at(blockIdOf(edit.block));
    if (index < 0) blocks.push(edit);
    else blocks[index] = { ...blocks[index]!, block: edit.block };
  }
  for (const gone of later.removed) {
    const index = at(gone.id);
    if (index < 0) {
      removed.push(gone);
      continue;
    }
    const earlier = blocks[index]!;
    blocks.splice(index, 1);
    if (earlier.made !== true) removed.push({ id: gone.id, base: earlier.base ?? gone.base });
  }
  return { blocks, removed };
}










export function copyWithEditsHeldBy(view: readonly unknown[], copy: readonly unknown[], edits: ClosingEditsRead,
  same: SameBlock, whole: boolean): boolean {
  if (edits.removed.length && !whole) return false;
  const laid = closingEditsOnto(copy, edits);
  if (!laid.length) return false;
  const byId = new Map<string, unknown>();
  const plain = new Set<string>();
  for (const block of view) {
    const id = blockIdOf(block);
    if (id === null) plain.add(JSON.stringify(block));
    else if (!byId.has(id)) byId.set(id, block);
  }
  if (edits.removed.some((gone) => byId.has(gone.id))) return false;
  return laid.every((block) => {
    const id = blockIdOf(block);
    if (id === null) return plain.has(JSON.stringify(block));
    const shown = byId.get(id);
    return shown !== undefined && same(shown, block);
  });
}

function windowSwitch(name: string): boolean {
  try {
    return typeof window !== "undefined" && (window as unknown as Record<string, unknown>)[name] === true;
  } catch {
    return false;
  }
}



export function partsCopyByBlockOff(): boolean {
  return windowSwitch("__docsPartsCopyByBlockOff");
}


export function staleHeldWithEditsOff(): boolean {
  return windowSwitch("__docsStaleHeldWithEditsOff");
}

/** Whether a reopening says a copy by block (partsCopyEdits) rather than
 * merging it whole: a page held as parts, the copy made on its stored body (a
 * parts body, `madeOnParts` parts; the body any merge of it would be made
 * against, `againstParts`), the page past the copy's base. */
export function takesPartsCopyByBlock(state: { partsPage: boolean; sameBase: boolean; madeOnParts: number; againstParts: number;
  closingFixOff: boolean }): boolean {
  return state.partsPage && !state.sameBase && state.madeOnParts > 1 && state.againstParts > 1 && !state.closingFixOff &&
    !partsCopyByBlockOff();
}

/**
 * Whether the view holds a stale copy, so it may go unoffered: every block of
 * the copy as it is (its JSON), or -- its tab's closing edits laid on it --
 * as its tab left it (copyWithEditsHeldBy). "copy", "with-edits", or null:
 * not held, offered, nothing deleted.
 */
export function staleCopyHeld(view: readonly unknown[] | null, copy: readonly unknown[] | null, edits: ClosingEditsRead | null,
  same: SameBlock, whole: boolean): "copy" | "with-edits" | null {
  if (!view || !copy || !copy.length) return null;
  const have = new Set(view.map((block) => JSON.stringify(block)));
  if (copy.every((block) => have.has(JSON.stringify(block)))) return "copy";
  if (edits && !staleHeldWithEditsOff() && copyWithEditsHeldBy(view, copy, edits, same, whole)) return "with-edits";
  return null;
}







export function partsCopyNeedsWholePage(copy: readonly unknown[], base: readonly unknown[]): boolean {
  const inBase = new Set(base.map(blockIdOf));
  return copy.some((block) => !inBase.has(blockIdOf(block)));
}
