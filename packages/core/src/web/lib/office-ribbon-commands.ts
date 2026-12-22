/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export interface RibbonCommandEntry {
  /** `ribbon:<tab>:<control id or test id>` -- or the id a registered command was given. */
  id: string;
  label: string;
  /** The tab's own key (the active tab the strip was given) and its name as drawn. */
  tab: string;
  tabLabel: string;
  shortcut?: string;
  /** The presses that run it, in order: test ids (or control ids) looked up in the editor's window. */
  path: readonly string[];
  /**
   * For a command its editor registers: the handler itself (the same one its menu item calls), in place of a
   * path of presses -- for a command whose menu cannot be opened from outside (a code file's Rename lives in a
   * menu that is mounted only inside the title row's "more" panel).
   */
  run?: () => void;
  /** With `run`: whether the command is unavailable right now. */
  unavailable?: () => boolean;
  /** A choice among several (an encoding): whether it is the one in effect, marked in the search as its menu marks it. */
  current?: () => boolean;
  keywords?: readonly string[];
}

const RIBBON_PREFIX = "ribbon:";
const RAIL_PREFIX = "rail:";
const catalogs = new Map<string, Map<string, RibbonCommandEntry>>();

/** The ribbon a strip or a search belongs to: named by its tab row. */
export function ribbonKeyOf(root: Element | null | undefined): string | null {
  const skin = root?.closest(".office-ribbon-skin") ?? root;
  const tabs = skin?.querySelector(".note-editor-ribbon-tabs") ?? root?.querySelector?.(".note-editor-ribbon-tabs");
  return tabs?.getAttribute("data-testid") ?? null;
}

const COMMAND = 'button, [role="button"], [role="combobox"], [role="menuitemcheckbox"], input[type="checkbox"]';

function nameOf(element: Element): string {
  const said = (element.getAttribute("aria-label") ?? element.getAttribute("title") ?? "").trim() || (element.textContent ?? "").replace(/\s+/gu, " ").trim();
  // "Bold: select text first" / "Paste (Ctrl+V)" / "Font settings…" -- the name alone
  return said.split(/[:：]\s|\s—\s/u)[0].replace(/\s*[（(][^）)]*[)）]\s*$/u, "").replace(/…$/u, "").trim();
}

function idOf(element: Element): string | null {
  return element.getAttribute("data-control-id") ?? element.getAttribute("data-testid");
}

 
export function recordRibbonCommands(track: HTMLElement, tab: string): void {
  const key = ribbonKeyOf(track);
  if (!key || !tab) return;
  const skin = track.closest(".office-ribbon-skin");
  const tabLabel = (skin?.querySelector('.note-editor-ribbon-tabs [role="tab"][aria-selected="true"]')?.textContent ?? tab).trim();
  let catalog = catalogs.get(key);
  if (!catalog) catalogs.set(key, (catalog = new Map()));
  const named = new Set<string>();
  for (const [id, entry] of catalog) if (entry.tab === tab && id.startsWith(RIBBON_PREFIX)) catalog.delete(id);
  for (const element of Array.from(track.querySelectorAll<HTMLElement>(COMMAND))) {
    const press = element.getAttribute("data-testid");
    const label = nameOf(element);
    // A command is pressed by its test id; a nameless arrow, a second face of the same command, is not another command.
    if (!press || !label || label.length > 60 || named.has(label)) continue;
    if (element.closest('[class*="OfficeRibbonGallery_viewport"], [data-ribbon-single-skip]')) continue;
    named.add(label);
    const id = `${RIBBON_PREFIX}${tab}:${idOf(element) ?? press}`;
    const shortcut = (element.getAttribute("aria-keyshortcuts") ?? "").trim() || undefined;
    catalog.set(id, { id, label, tab, tabLabel, path: [press], ...(shortcut ? { shortcut } : {}) });
  }
}

/**
 * Record the quick actions of the window's top row (the rail beside the tabs): the ones the row has no room for
 * are found by the command search like the commands the single line leaves out. Called by OfficeRibbonTabs.
 */
export function recordRailCommands(rail: HTMLElement): void {
  const key = ribbonKeyOf(rail);
  if (!key) return;
  let catalog = catalogs.get(key);
  if (!catalog) catalogs.set(key, (catalog = new Map()));
  for (const id of Array.from(catalog.keys())) if (id.startsWith(RAIL_PREFIX)) catalog.delete(id);
  const group = (rail.getAttribute("aria-label") ?? "").trim();
  const named = new Set<string>();
  for (const element of Array.from(rail.querySelectorAll<HTMLElement>('button, [role="button"]'))) {
    const press = element.getAttribute("data-testid");
    const label = nameOf(element);
    if (!press || !label || label.length > 60 || named.has(label) || element.closest('[role="menu"], [role="dialog"]')) continue;
    named.add(label);
    const id = `${RAIL_PREFIX}${press}`;
    const shortcut = (element.getAttribute("aria-keyshortcuts") ?? "").trim() || undefined;
    catalog.set(id, { id, label, tab: "", tabLabel: group, path: [press], ...(shortcut ? { shortcut } : {}) });
  }
}

/** A command the ribbon reaches through a menu of its own: registered once by its editor (returns the undo). */
export function registerRibbonCommand(ribbonKey: string, entry: RibbonCommandEntry): () => void {
  let catalog = catalogs.get(ribbonKey);
  if (!catalog) catalogs.set(ribbonKey, (catalog = new Map()));
  catalog.set(entry.id, entry);
  return () => {
    if (catalogs.get(ribbonKey)?.get(entry.id) === entry) catalogs.get(ribbonKey)?.delete(entry.id);
  };
}

/** The name a search shows: a choice in effect carries a check mark, as its radio item does. */
export function ribbonCommandLabel(entry: RibbonCommandEntry): string {
  return entry.current?.() ? `${entry.label} ✓` : entry.label;
}

export function ribbonCommandEntries(ribbonKey: string | null): readonly RibbonCommandEntry[] {
  return ribbonKey ? Array.from(catalogs.get(ribbonKey)?.values() ?? []) : [];
}

export function isRibbonCommandId(id: string, ribbonKey: string | null): boolean {
  return ribbonKey !== null && (catalogs.get(ribbonKey)?.has(id) ?? false);
}

const find = (root: ParentNode, id: string): HTMLElement | null =>
  root.querySelector<HTMLElement>(`[data-testid="${CSS.escape(id)}"]`) ?? root.querySelector<HTMLElement>(`[data-control-id="${CSS.escape(id)}"]`);

function unavailable(element: HTMLElement): boolean {
  return (element as HTMLButtonElement).disabled === true || element.getAttribute("aria-disabled") === "true";
}

/** Whether the ribbon's own button is unavailable right now (unknown, so available, while its tab is not in view). */
export function ribbonCommandDisabled(root: ParentNode, entry: RibbonCommandEntry): boolean {
  if (entry.run) return entry.unavailable?.() ?? false;
  const element = entry.path.length === 1 ? find(root, entry.path[0]) : null;
  return element ? unavailable(element) : false;
}

/**
 * Press a control as a person does. A control that opens a menu opens on the pointer going down (Radix) or on the
 * click (the ribbon's own menus): both are sent. One the single line has left out is not drawn, and its menu would
 * hang from nowhere: it is drawn at the end of the line (`data-ribbon-summoned`) for as long as its menu is open.
 */
function press(element: HTMLElement): void {
  const opens = element.hasAttribute("aria-haspopup") || element.hasAttribute("aria-expanded");
  const leftOut = element.closest<HTMLElement>("[data-ribbon-overflowed], [data-rail-left-out]");
  if (opens && leftOut) {
    leftOut.setAttribute("data-ribbon-summoned", "");
    const dismiss = () => {
      if (element.getAttribute("aria-expanded") === "true" || element.getAttribute("data-state") === "open") return;
      leftOut.removeAttribute("data-ribbon-summoned");
      watch.disconnect();
      window.clearTimeout(giveUp);
    };
    const watch = new MutationObserver(dismiss);
    watch.observe(element, { attributes: true, attributeFilter: ["aria-expanded", "data-state"] });
    // it never opened (a dialog came up instead, or nothing): put it away again
    const giveUp = window.setTimeout(dismiss, 1500);
  }
  if (opens && typeof PointerEvent !== "undefined") {
    element.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, cancelable: true, button: 0, pointerType: "mouse" }));
    element.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, cancelable: true, button: 0, pointerType: "mouse" }));
  }
  element.click();
}

const settle = () => new Promise<void>((resolve) => requestAnimationFrame(() => requestAnimationFrame(() => resolve())));

/**
 * Run a command by pressing the ribbon's own control(s) inside `root` (the editor's window). The tab that holds it
 * is opened first when it is not the one in view. False when a control of the path is not there or is unavailable.
 */
export async function runRibbonCommand(root: ParentNode, ribbonKey: string | null, id: string): Promise<boolean> {
  const entry = ribbonKey ? catalogs.get(ribbonKey)?.get(id) : undefined;
  if (!entry) return false;
  if (entry.run) {
    if (entry.unavailable?.()) return false;
    // after whatever chose it (a palette closing, the focus going back to the editor) has finished
    await new Promise<void>((resolve) => window.setTimeout(resolve, 60));
    entry.run();
    return true;
  }
  // A command reached through a menu: let whatever chose it (a palette closing, the focus going back to the
  // editor) finish first, or the menu it opens is dismissed as an outside interaction before its item is pressed.
  if (entry.path.length > 1) await new Promise<void>((resolve) => window.setTimeout(resolve, 120));
  for (const [at, step] of entry.path.entries()) {
    let element = find(root, step);
    if (!element && at === 0 && entry.tab) {
      const tab = Array.from(root.querySelectorAll<HTMLElement>('.note-editor-ribbon-tabs [role="tab"]')).find((candidate) => {
        const name = candidate.getAttribute("data-testid") ?? candidate.id;
        return name.endsWith(`-tab-${entry.tab}`);
      });
      tab?.click();
      await settle();
      element = find(root, step);
    }
    // a menu's items live outside the window (a portal): looked up in the page once the menu is open
    for (let tries = 0; !element && at > 0 && tries < 20; tries += 1) {
      element = find(document, step);
      if (!element) await new Promise<void>((resolve) => window.setTimeout(resolve, 30));
    }
    if (!element || unavailable(element)) return false;
    press(element);
    if (at < entry.path.length - 1) await settle();
  }
  return true;
}

export function resetRibbonCommandsForTest(): void {
  catalogs.clear();
}
