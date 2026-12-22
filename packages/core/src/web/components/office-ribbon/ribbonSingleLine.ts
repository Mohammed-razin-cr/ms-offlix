/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { ribbonPriorityOf, type RibbonPriority } from "../../lib/office-ribbon-display";

/**
 * What one command is, whatever stack, row, fieldset or wrapper its ribbon
 * keeps it in (every editor's ribbon nests them differently, under class
 * names of its own): a ribbon control, a native control, a split button as a
 * whole, a gallery as a whole. Everything above a command dissolves;
 * anything else at the leaves (a label, a rule) is dropped from the line.
 */
const UNIT =
  '.office-ribbon-control, button, select, input, textarea, [role="combobox"], [role="button"], [class*="OfficeRibbonGallery_gallery"], [class*="OfficeHomeRibbon_numberField__"], [data-ribbon-unit-root]';
/** A control a person types into or chooses from: what a name beside it is the name of. */
const FIELD =
  'input:not([type="checkbox"]):not([type="radio"]):not([type="button"]):not([type="hidden"]), select, textarea, [role="combobox"], [role="spinbutton"], [class*="OfficeHomeRibbon_numberField__"]';
const NATIVE_CONTROL = "input, select, textarea";
const NEVER_UNIT = "[data-ribbon-single-skip]";
/** A group's dialog launcher: the classic ribbon's; the single line has none. */
const LAUNCHER = ".office-ribbon-group-launcher";
const GALLERY = '[class*="OfficeRibbonGallery_gallery"], [data-ribbon-gallery]';

export interface SingleLineUnit {
  element: HTMLElement;
  priority: RibbonPriority;
  /** Index of the top-level group the command came from. */
  group: number;
}

function shown(element: HTMLElement): boolean {
  const view = element.ownerDocument.defaultView;
  if (!view) return true;
  return view.getComputedStyle(element).display !== "none";
}

/** The commands directly under `element`: the outermost matches, the hidden and the excluded left out. */
function commandsIn(element: HTMLElement): HTMLElement[] {
  const found: HTMLElement[] = [];
  const visit = (node: HTMLElement) => {
    for (const child of Array.from(node.children)) {
      if (!(child instanceof HTMLElement) || child.matches(NEVER_UNIT) || !shown(child)) continue;
      if (child.matches(UNIT) || isLabelOfAControl(child)) found.push(child);
      else visit(child);
    }
  };
  visit(element);
  return found;
}

/** A `label` that holds its control: the box and its name are one command. */
function isLabelOfAControl(element: HTMLElement): boolean {
  return element.tagName === "LABEL" && element.querySelector(NATIVE_CONTROL) !== null;
}

/**
 * A wrapper that is one field with its name: exactly one command in it, that
 * command a field, and something beside it that names it (words or an icon).
 */
function isNamedField(element: HTMLElement): boolean {
  const commands = commandsIn(element);
  if (commands.length !== 1) return false;
  const [command] = commands;
  if (!command.matches(FIELD) && command.querySelector(FIELD) === null) return false;
  const words = (element.textContent ?? "").replace(command.textContent ?? "", "").trim();
  if (words.length > 0) return true;
  return Array.from(element.querySelectorAll("svg, img")).some((icon) => !command.contains(icon));
}

export function clearSingleLine(track: HTMLElement): void {
  track.querySelectorAll<HTMLElement>("[data-ribbon-single-flat]").forEach((element) => element.removeAttribute("data-ribbon-single-flat"));
  track.querySelectorAll<HTMLElement>("[data-ribbon-single-drop]").forEach((element) => element.removeAttribute("data-ribbon-single-drop"));
  track.querySelectorAll<HTMLElement>("[data-ribbon-unit]").forEach((element) => {
    element.removeAttribute("data-ribbon-unit");
    element.removeAttribute("data-ribbon-field");
    undress(element);
    element.removeAttribute("data-ribbon-overflowed");
    element.removeAttribute("data-ribbon-group-start");
    element.removeAttribute("data-ribbon-line-start");
    element.style.removeProperty("order");
  });
}

/**
 * Mark the track for one line. Call with the classic layout in effect
 * (clearSingleLine first): which groups the tab shows is read from their
 * computed display, so every editor's own tab gating is honoured.
 */
export function collectSingleLineUnits(track: HTMLElement, ribbonId: string | undefined, tab: string): SingleLineUnit[] {
  const units: SingleLineUnit[] = [];
  let group = -1;
  const push = (element: HTMLElement) => units.push({ element, priority: ribbonPriorityOf(ribbonId, element, tab), group });
  const visit = (element: HTMLElement, top: boolean) => {
    if (element.matches(NEVER_UNIT) || !shown(element)) return;
    if (top) group += 1;
    if (element.matches(LAUNCHER)) {
      element.setAttribute("data-ribbon-single-drop", "");
      return;
    }
    if (element.matches(UNIT)) {
      push(element);
      return;
    }
    // A check box with its name, a field with its name: one command (never a whole group).
    if (isLabelOfAControl(element) || (!top && element.childElementCount > 0 && isNamedField(element))) {
      element.setAttribute("data-ribbon-field", "");
      push(element);
      return;
    }
    // A wrapper with a command somewhere in it dissolves; one with none (a name, an icon on its own) is no command.
    if (element.childElementCount > 0 && commandsIn(element).length > 0) {
      element.setAttribute("data-ribbon-single-flat", "");
      for (const child of Array.from(element.children)) if (child instanceof HTMLElement) visit(child, false);
      return;
    }
    element.setAttribute("data-ribbon-single-drop", "");
  };
  for (const child of Array.from(track.children)) if (child instanceof HTMLElement) visit(child, true);
  // Order: priority first, the ribbon's own order within a priority.
  units.forEach((unit) => {
    unit.element.setAttribute("data-ribbon-unit", "");
    unit.element.style.order = String(unit.priority);
    dress(unit);
  });
  return units;
}

/**
 * After the browser has laid the line out: mark what wrapped, and where a
 * new group begins on the line (for the hairline between groups). Returns
 * how many commands did not fit (they are not shown).
 *
 * The hairline's own gap moves the commands after it, so the line is read
 * again after marking until the marks stand: a command the gap pushed off
 * the first line is left out like the others, never cut off unmarked.
 */
export function markSingleLineOverflow(units: readonly SingleLineUnit[]): number {
  if (units.length === 0) return 0;
  const ordered = units
    .map((unit, index) => ({ unit, index }))
    .sort((a, b) => a.unit.priority - b.unit.priority || a.index - b.index);
  const mark = (element: HTMLElement, name: string, on: boolean): boolean => {
    if (element.hasAttribute(name) === on) return false;
    if (on) element.setAttribute(name, "");
    else element.removeAttribute(name);
    return true;
  };
  // Where lines and groups begin decides the gaps, and the gaps decide where lines begin: settle those first.
  for (let pass = 0; pass < 4; pass += 1) {
    let changed = false;
    let previousGroup = -1;
    let previousTop = Number.NaN;
    const tops = ordered.map((entry) => entry.unit.element.offsetTop);
    ordered.forEach((entry, at) => {
      const element = entry.unit.element;
      changed = mark(element, "data-ribbon-line-start", tops[at] !== previousTop) || changed;
      changed = mark(element, "data-ribbon-group-start", entry.unit.group !== previousGroup) || changed;
      previousGroup = entry.unit.group;
      previousTop = tops[at];
    });
    if (!changed) break;
  }
  // Being left out is read last, from the line as it stands (while measuring, a command left out is still in its place).
  const tops = ordered.map((entry) => entry.unit.element.offsetTop);
  const firstTop = Math.min(...tops);
  let overflowed = 0;
  ordered.forEach((entry, at) => {
    const over = tops[at] > firstTop + 6;
    if (over) overflowed += 1;
    mark(entry.unit.element, "data-ribbon-overflowed", over);
  });
  return overflowed;
}

/* ------------------------------------------------------------------------
 * One control for every command (CONTRACTS section 4, 11.5)
 *
 * On the line a command is always the same thing: 32px high, a 20px icon,
 * its name to the right when it is shown, an arrow after the name when it
 * opens something. Never an icon over a name. Each editor's ribbon builds
 * its commands from wrappers of its own; here they are read for what they
 * hold -- icon, words, arrow, a nested button, a field -- and those are
 * marked. The shared stylesheet lays out the marks and dissolves every
 * wrapper in between, so no editor's module CSS decides how a command
 * stands on the line.
 * ---------------------------------------------------------------------- */

const DRESS_MARKS = [
  "data-ribbon-icon", "data-ribbon-text", "data-ribbon-arrow", "data-ribbon-part", "data-ribbon-keep", "data-ribbon-wrap", "data-ribbon-empty",
  "data-ribbon-name", "data-ribbon-words", "data-ribbon-kind", "data-ribbon-current", "data-ribbon-words-only", "data-ribbon-value-box", "data-ribbon-renamed",
] as const;
const KEEP = 'input, select, textarea, [role="combobox"], [role="spinbutton"], [role="slider"], [class*="OfficeHomeRibbon_numberField__"], [data-ribbon-keep-root]';
const ARROW_HINT = /disclosure|chevron|caret|splittrigger|dropdown-?indicator|menu-?indicator|__arrow|expand/i;
const PART = 'button, [role="button"], a[href]';

function undress(unit: HTMLElement): void {
  const strip = (element: Element) => DRESS_MARKS.forEach((name) => element.removeAttribute(name));
  strip(unit);
  unit.querySelectorAll(DRESS_MARKS.map((name) => `[${name}]`).join(",")).forEach(strip);
  if (unit.hasAttribute("data-ribbon-title-set")) {
    unit.removeAttribute("title");
    unit.removeAttribute("data-ribbon-title-set");
  }
}

function ownWords(element: Element): string {
  let words = "";
  element.childNodes.forEach((node) => {
    if (node.nodeType === 3) words += node.nodeValue ?? "";
  });
  return words.trim();
}

function looksLikeArrow(element: Element, stop: Element): boolean {
  for (let at: Element | null = element; at && at !== stop; at = at.parentElement) {
    if (at.getAttribute("data-office-control-part") === "disclosure" || at.getAttribute("data-office-home-menu-part") === "trigger") return true;
    // the house chevron, whatever box it is drawn in (a font-name box's own arrow)
    if (/chevron|caret|disclosure/i.test(at.getAttribute("data-office-semantic-icon") ?? "")) return true;
    const names = `${typeof at.className === "string" ? at.className : (at.getAttribute("class") ?? "")} ${at.getAttribute("data-testid") ?? ""}`;
    if (ARROW_HINT.test(names)) return true;
  }
  return false;
}

/** The name a command is known by: what its tooltip says and, where it has no words of its own, what stands beside its icon. */
export function singleLineUnitName(unit: HTMLElement): string {
  const named = [unit, ...Array.from(unit.querySelectorAll<HTMLElement>("[aria-label], [title]"))];
  for (const element of named) {
    const name = (element.getAttribute("aria-label") ?? element.getAttribute("title") ?? "").trim();
    // "Bold: select text first" -- the reason a command is unavailable is not its name
    if (name) return name.split(/[:：]\s/u)[0].trim();
  }
  return (unit.textContent ?? "").replace(/\s+/gu, " ").trim();
}

/** A gallery's current choice, as the gallery itself marks it; else the gallery's own name. An editor may state it: `data-ribbon-current`. */
export function singleLineGalleryCurrent(gallery: HTMLElement): string {
  const stated = gallery.getAttribute("data-ribbon-current-value");
  if (stated && stated.trim()) return stated.trim();
  const chosen = gallery.querySelector<HTMLElement>('[aria-pressed="true"], [aria-selected="true"], [aria-checked="true"], [data-selected="true"]');
  const name = chosen ? (chosen.getAttribute("aria-label") ?? chosen.getAttribute("title") ?? chosen.textContent ?? "").replace(/\s+/gu, " ").trim() : "";
  // "This presentation: Classic" -- the choice is what follows the colon
  const value = name.includes(": ") ? name.slice(name.lastIndexOf(": ") + 2) : name.includes("：") ? name.slice(name.lastIndexOf("：") + 1) : name;
  return value || (gallery.getAttribute("aria-label") ?? "").trim();
}

/** Galleries state their current choice: read again when a choice changes. */
export function refreshSingleLineCurrent(units: readonly SingleLineUnit[]): void {
  for (const unit of units) {
    if (unit.element.getAttribute("data-ribbon-kind") !== "gallery") continue;
    const current = singleLineGalleryCurrent(unit.element) || unit.element.getAttribute("data-ribbon-name") || "";
    if (unit.element.getAttribute("data-ribbon-current") !== current) unit.element.setAttribute("data-ribbon-current", current);
  }
}

function dress(unit: SingleLineUnit): void {
  const root = unit.element;
  const name = singleLineUnitName(root);
  if (root.matches(GALLERY)) {
    // A gallery is a button that states its current choice and opens the whole gallery under itself.
    root.setAttribute("data-ribbon-kind", "gallery");
    root.setAttribute("data-ribbon-current", singleLineGalleryCurrent(root) || name);
    root.setAttribute("data-ribbon-name", (root.getAttribute("aria-label") ?? name).trim());
    root.setAttribute("data-ribbon-words", "on");
    // what the gallery is (the button itself says only the current choice)
    if (!root.hasAttribute("title") && root.getAttribute("data-ribbon-name")) {
      root.setAttribute("title", root.getAttribute("data-ribbon-name")!);
      root.setAttribute("data-ribbon-title-set", "");
    }
    return;
  }
  let icons = 0;
  let texts = 0;
  let keeps = 0;
  let parts = 0;
  const walk = (element: HTMLElement, container: HTMLElement) => {
    for (const child of Array.from(element.children)) {
      if (!(child instanceof HTMLElement) && !(child instanceof SVGElement)) continue;
      const node = child as HTMLElement;
      if (node.matches(KEEP)) {
        node.setAttribute("data-ribbon-keep", "");
        keeps += 1;
        continue;
      }
      const tag = node.tagName.toLowerCase();
      if (tag === "svg" || tag === "img" || tag === "canvas") {
        // The icon is the largest box around the drawing that holds no words (a glyph with its colour bar stays whole).
        let box: HTMLElement = node;
        while (box.parentElement && box.parentElement !== container && box.parentElement !== root && (box.parentElement.textContent ?? "").trim() === "" && !box.parentElement.matches(PART)) box = box.parentElement;
        if (looksLikeArrow(box, container)) box.setAttribute("data-ribbon-arrow", "");
        else {
          box.setAttribute("data-ribbon-icon", "");
          icons += 1;
        }
        continue;
      }
      if (node.hasAttribute("data-ribbon-icon") || node.hasAttribute("data-ribbon-arrow")) continue;
      if (node.matches(PART)) {
        node.setAttribute("data-ribbon-part", looksLikeArrow(node, root) ? "arrow" : "main");
        parts += 1;
        walk(node, node);
        continue;
      }
      if (ownWords(node) !== "") {
        node.setAttribute("data-ribbon-text", "");
        texts += 1;
        continue;
      }
      if (node.childElementCount === 0) {
        // a check box's box, drawn empty while unchecked, is its icon; any other empty box is nothing
        if (root.tagName === "LABEL" && root.querySelector('input[type="checkbox"], input[type="radio"]')) {
          node.setAttribute("data-ribbon-icon", "");
          icons += 1;
        } else node.setAttribute("data-ribbon-empty", "");
        continue;
      }
      // a drawing somewhere below, and no words anywhere: this whole box is the icon
      if ((node.textContent ?? "").trim() === "" && node.querySelector("svg, img, canvas") && !node.querySelector(`${PART}, ${KEEP}`)) {
        if (looksLikeArrow(node, container)) node.setAttribute("data-ribbon-arrow", "");
        else {
          node.setAttribute("data-ribbon-icon", "");
          icons += 1;
        }
        continue;
      }
      node.setAttribute("data-ribbon-wrap", "");
      walk(node, container);
    }
  };
  if (ownWords(root) !== "" && root.childElementCount === 0) texts += 1;
  walk(root, root);
  // A command that draws a preview in letters beside its name (a fraction's "x/y", a script's "e x") has several
  // pieces of words; its name is the one that says what it is called. The others are its picture: with no icon of
  // its own the first of them stands as the icon, the rest are not drawn.
  const worded = Array.from(root.querySelectorAll<HTMLElement>("[data-ribbon-text]"));
  if (worded.length > 1 && name) {
    const said = (element: HTMLElement) => (element.textContent ?? "").replace(/\s+/gu, " ").trim();
    const label = worded.find((element) => said(element) === name) ?? null;
    if (label) {
      for (const element of worded) {
        if (element === label) continue;
        element.removeAttribute("data-ribbon-text");
        if (icons === 0) {
          element.setAttribute("data-ribbon-icon", "");
          icons += 1;
        } else element.setAttribute("data-ribbon-empty", "");
        texts -= 1;
      }
    }
  }
  // A box that states a value and opens a list (the font's name): a field, though it is a button underneath.
  const valueBox = keeps === 0 && root.matches('[role="combobox"]');
  if (valueBox) root.setAttribute("data-ribbon-value-box", "");
  root.setAttribute("data-ribbon-kind", keeps > 0 || valueBox ? "field" : parts > 1 ? "split" : "button");
  // Words of its own, or its name drawn for it (an icon-only command) when names are shown.
  if (texts === 0 && name && !root.matches('[role="combobox"]')) root.setAttribute("data-ribbon-name", name);
  // A check box whose own words are only half its name ("View" under a "Gridlines" heading the line does not
  // show) is drawn with the whole name it carries for assistive tech: "Gridlines · View".
  const box = root.tagName === "LABEL" ? root.querySelector<HTMLInputElement>('input[type="checkbox"][aria-label], input[type="radio"][aria-label]') : null;
  const whole = box ? (box.getAttribute("aria-label") ?? "").trim() : "";
  const ownText = (root.textContent ?? "").replace(/\s+/gu, " ").trim();
  // ("Always use subtitles: not supported yet" is the box's own name and why it is unavailable -- not a longer name.)
  if (whole && whole !== ownText && !(ownText && whole.startsWith(ownText))) {
    root.setAttribute("data-ribbon-name", whole.replace(/\s*[:：]\s*/u, " · "));
    root.setAttribute("data-ribbon-renamed", "");
  }
  // The first choice of commands states its name; a field always does (a box says nothing); the rest are their icon.
  const wordsOnly = icons === 0;
  root.setAttribute("data-ribbon-words", unit.priority === 1 || wordsOnly || keeps > 0 || valueBox ? "on" : "off");
  if (wordsOnly) root.setAttribute("data-ribbon-words-only", "");
  // The tooltip names every command and its shortcut (an icon alone must be askable).
  if (!root.hasAttribute("title") && !root.querySelector("[title]") && name) {
    const keys = (root.getAttribute("aria-keyshortcuts") ?? root.querySelector("[aria-keyshortcuts]")?.getAttribute("aria-keyshortcuts") ?? "").trim();
    root.setAttribute("title", keys ? `${name} (${keys.replace(/\+/gu, "+")})` : name);
    root.setAttribute("data-ribbon-title-set", "");
  }
}

/**
 * Make the line fit, as the simplified ribbon does: names go first, commands after.
 * While something wraps, the names of the first-choice commands are taken off from the end of the line; what still
 * wraps is left out of the line. Call after collectSingleLineUnits, with the single-line stylesheet in effect.
 * Returns how many commands were left out.
 */
export function fitSingleLine(units: readonly SingleLineUnit[]): number {
  const line = units;
  if (line.length === 0) return 0;
  const wraps = () => {
    const tops = line.map((unit) => unit.element.offsetTop);
    const first = Math.min(...tops);
    return tops.some((top) => top > first + 6);
  };
  const named = line
    .map((unit, index) => ({ unit, index }))
    .filter(({ unit }) => unit.element.getAttribute("data-ribbon-words") === "on" && !unit.element.hasAttribute("data-ribbon-words-only") && ["button", "split"].includes(unit.element.getAttribute("data-ribbon-kind") ?? "") &&
      // a check box keeps its name whatever the room: a bare box says nothing about what it turns on
      !unit.element.hasAttribute("data-ribbon-field") && unit.element.tagName !== "LABEL")
    .sort((a, b) => b.unit.priority - a.unit.priority || b.index - a.index);
  for (const { unit } of named) {
    if (!wraps()) break;
    unit.element.setAttribute("data-ribbon-words", "off");
  }
  return markSingleLineOverflow(units);
}
