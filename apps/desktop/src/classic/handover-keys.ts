/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The keys typed for a Word document handed to the running app, held by the app
 * itself from the moment it hands the document over until the page holds them.
 *
 * A document double-clicked while the app runs is handed to the page shown
 * (mrai:documents-opened); the page asks for its files, then starts holding
 * what is typed for it (web lib/editor/held-keys `holdKeysForOpeningDocument`).
 * Under load the page's main thread handled the first keys typed after the
 * double-click before it had handled the hand-over: they reached the page with
 * no hold yet and were lost (open1s-10 keygate at load 55-84: 6 and 1 of 40,
 * always the first ones). The app's main process sees every key before the
 * page does (`before-input-event`), so it holds them from the hand-over itself:
 * each typing key is kept, in order, and kept from the page (prevented), until
 * the page takes them (`take`, mrai:take-handover-keys) as its own hold starts.
 * Taken, they are the app's no more (taken once: none is typed twice), and keys
 * from then on reach the page, whose hold is already listening (none lost at
 * the seam: the page asks only once its hold listens, and the app prevents every
 * key it sees until the ask arrives).
 *
 * Each character is held as the key the app was given names it (`input.key`: Shift+q is "Q", Shift+1 "!",
 * a full-width "，" from a Chinese layout as it is, Option+a "å"), never rebuilt from its key code, and typed
 * as that character. Held as the page's hold holds them (the same kinds: characters, Enter,
 * Backspace, Delete, Tab, the arrows, Bold/Italic/Underline); any other key and
 * shortcut goes to the page as ever. An input method's key (composing,
 * "Process", a dead key) ends the hold at once: the composition is the page's
 * (its capture field holds the committed text), and no later key may overtake
 * it. The hold stops listening after `longestMs` (what it holds waits to be
 * taken) and ends with the page's document (a navigation, the window gone).
 */

/** A held key, as the page's hold keeps it (web lib/editor/held-keys HeldKey). */
export type HandoverKey =
  | { kind: "text"; text: string }
  | { kind: "enter"; shift: boolean }
  | { kind: "backspace" }
  | { kind: "delete" }
  | { kind: "tab"; shift: boolean }
  | { kind: "arrow"; key: "ArrowLeft" | "ArrowRight" | "ArrowUp" | "ArrowDown" }
  | { kind: "shortcut"; name: string };

/** The part of Electron's `Input` the hold reads. */
export interface HandoverInput {
  type: string;
  key: string;
  isComposing?: boolean;
  shift?: boolean;
  control?: boolean;
  alt?: boolean;
  meta?: boolean;
}

/** The part of Electron's WebContents the hold uses. */
export interface HandoverContents {
  on(event: "before-input-event", listener: (event: { preventDefault(): void }, input: HandoverInput) => void): unknown;
  on(event: "did-start-navigation", listener: (details: { isMainFrame?: boolean; isSameDocument?: boolean }) => void): unknown;
  once(event: "destroyed", listener: () => void): unknown;
  removeListener(event: string, listener: (...args: never[]) => void): unknown;
}

const ARROWS = new Set(["ArrowLeft", "ArrowRight", "ArrowUp", "ArrowDown"]);
const SAFE_SHORTCUTS = new Set(["b", "i", "u"]);

/** What the hold does with `input`: keep it (the key), let it through ("pass"),
 * or end the hold ("stop": an input method's key). */
export function handoverKeyOf(input: HandoverInput): HandoverKey | "pass" | "stop" {
  if (input.type !== "keyDown") return "pass";
  if (input.isComposing || input.key === "Process" || input.key === "Dead" || input.key === "Unidentified") return "stop";
  if (input.meta || input.control) {
    if (input.alt || input.shift) return "pass";
    const key = input.key.length === 1 ? input.key.toLowerCase() : "";
    return SAFE_SHORTCUTS.has(key) ? { kind: "shortcut", name: `Mod-${key}` } : "pass";
  }
  // An Option character (macOS: Option+e is a dead key, "Dead" above; Option+a is "å") is the character it
  // types, held as that character: let through, it would overtake the keys held before it.
  if (input.alt) return input.key.length === 1 && input.key !== " " ? { kind: "text", text: input.key } : "pass";
  if (input.key === "Tab") return { kind: "tab", shift: input.shift === true };
  if (ARROWS.has(input.key)) return input.shift ? "pass" : { kind: "arrow", key: input.key as "ArrowLeft" };
  if (input.key.length === 1) return { kind: "text", text: input.key };
  if (input.key === "Enter") return { kind: "enter", shift: input.shift === true };
  if (input.shift) return "pass";
  if (input.key === "Backspace") return { kind: "backspace" };
  if (input.key === "Delete") return { kind: "delete" };
  return "pass";
}

/** How long the hold listens at most (the page's own hold: 30 s). */
export const HANDOVER_KEYS_LONGEST_MS = 30_000;
/** How many keys it holds at most (a typist's minutes of them). */
export const HANDOVER_KEYS_MOST = 20_000;

export interface HandoverKeyHold {
  /** Starts (or goes on) holding: a document was handed over. */
  start(): void;
  /** The keys held, in the order typed; the hold ends and forgets them. */
  take(): HandoverKey[];
  /** Whether it is holding now. */
  holding(): boolean;
}

/** The hold of one page (`contents`). */
export function handoverKeyHold(
  contents: HandoverContents,
  options: { longestMs?: number; setTimer?: typeof setTimeout; clearTimer?: typeof clearTimeout } = {},
): HandoverKeyHold {
  const setTimer = options.setTimer ?? setTimeout;
  const clearTimer = options.clearTimer ?? clearTimeout;
  let keys: HandoverKey[] = [];
  let listening = false;
  let timer: ReturnType<typeof setTimeout> | null = null;
  let attached = false;
  let gone = false;

  const stopListening = () => {
    listening = false;
    if (timer !== null) clearTimer(timer);
    timer = null;
  };
  const onInput = (event: { preventDefault(): void }, input: HandoverInput) => {
    if (!listening) return;
    const key = handoverKeyOf(input);
    if (key === "pass") return;
    if (key === "stop" || keys.length >= HANDOVER_KEYS_MOST) {
      // The input method's key, and every key after it, are the page's.
      stopListening();
      return;
    }
    event.preventDefault();
    keys.push(key);
  };
  const onNavigation = (details: { isMainFrame?: boolean; isSameDocument?: boolean }) => {
    // The page that would have taken them goes: the hold ends (its keys typed
    // into a page being left would reach nothing either).
    if (details?.isMainFrame === false || details?.isSameDocument) return;
    stopListening();
    keys = [];
  };
  const attach = () => {
    if (attached || gone) return;
    attached = true;
    contents.on("before-input-event", onInput);
    contents.on("did-start-navigation", onNavigation);
    contents.once("destroyed", () => {
      gone = true;
      stopListening();
      keys = [];
    });
  };

  return {
    start() {
      if (gone) return;
      attach();
      listening = true;
      if (timer !== null) clearTimer(timer);
      timer = setTimer(stopListening, options.longestMs ?? HANDOVER_KEYS_LONGEST_MS);
      (timer as { unref?: () => void }).unref?.();
    },
    take() {
      stopListening();
      const taken = keys;
      keys = [];
      return taken;
    },
    holding: () => listening,
  };
}

/** Whether `documents` include a Word document (the page holds keys for those only). */
export function handsOverWordDocument(documents: readonly string[]): boolean {
  return documents.some((document) => /\.(docx?|dotx?|docm|dotm|rtf|odt)$/i.test(document));
}
