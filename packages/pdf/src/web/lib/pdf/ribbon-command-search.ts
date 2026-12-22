/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The PDF window's command search over every Ribbon command.
 *
 * Office's Search box (Alt+Q, formerly Tell Me) finds a command on any tab,
 * whatever the window's width folded away, and choosing it does what the
 * command does: a menu command opens its menu. The PDF Ribbon is drawn from
 * components, not from a command table, and its search listed four fixed
 * commands: nothing of the Ribbon was found, and at 940-1020 px a command in
 * a collapsed group or a menu could not be reached at all (CONTRACTS
 * §11.5.1).
 *
 * `pdf-ribbon-commands.json` lists every command the Ribbon draws -- its
 * control (`data-testid`), its name (an i18n key), its tab, the group that
 * folds it, the menu that holds it. It is read off the Ribbon itself, tab by
 * tab with every group open and every menu opened
 * (tests/unit/pdf-ribbon-command-manifest.test.tsx writes it with
 * PDF_RIBBON_COMMANDS_UPDATE=1 and fails when the Ribbon and the list part).
 * A chosen command is run on the Ribbon as a person reaches it: its tab
 * chosen, its group unfolded when the window folded it, its menu opened, and
 * the control itself pressed -- so it runs exactly what the control runs,
 * with the control's own enabled state and reason.
 */
import manifest from "./pdf-ribbon-commands.json";

export interface PdfRibbonCommandEntry {
  /** The control's `data-testid`. */
  readonly id: string;
  /** Its name, an i18n key of the console-notebooks catalogue. */
  readonly labelKey: string;
  /** The tab that shows it; null for the title row's commands. */
  readonly tab: string | null;
  /** The group that folds it in a narrow window: its
   * `data-pdf-ribbon-collapsible` id (pdfRibbonFit). */
  readonly group?: string;
  /** The menu (its trigger's `data-testid`) that holds it. */
  readonly menu?: string;
}

/** A control the Ribbon drew, as the manifest test reads it. */
export interface PdfRibbonDrawnControl {
  readonly testId: string;
  /** Its accessible name: an i18n key (the test's translator answers keys),
   * perhaps followed by a reason or a second name. */
  readonly label: string;
  readonly tab: string | null;
  readonly group: string | null;
  readonly menu: string | null;
  readonly kind: "button" | "menuitem";
}

export const PDF_RIBBON_COMMANDS: readonly PdfRibbonCommandEntry[] =
  (manifest as readonly PdfRibbonCommandEntry[]).filter((entry) => (entry.tab === null || entry.tab === "home" || entry.tab === "insert") && !/translation|screenshot-latex/.test(entry.id));

const LEADING_KEY = /^[A-Za-z][\w-]*(?:\.[\w-]+)+/;

/** Controls that are not commands: the tabs, the page field, the scroll
 * arrows and collapsed groups' own buttons (their group's commands are). */
function isCommand(control: PdfRibbonDrawnControl): boolean {
  const id = control.testId;
  return !id.startsWith("pdf-ribbon-tab-") && !id.endsWith("-collapsed") &&
    !/-scroll-(left|right)$/.test(id);
}

/**
 * The manifest from the controls the Ribbon drew: one entry per command
 * name, as Office lists a command once however many tabs show it (the hand
 * tool on five tabs; a split button's face and its menu's item of the same
 * name: the face is kept, on the first tab that draws it), named by the
 * i18n key its accessible name starts with (`hasKey` says which are keys).
 */
export function pdfRibbonCommandEntriesFrom(
  drawn: readonly PdfRibbonDrawnControl[],
  hasKey: (key: string) => boolean,
): PdfRibbonCommandEntry[] {
  const byId = new Map<string, PdfRibbonCommandEntry>();
  const byName = new Map<string, string>();
  // Faces first, menu triggers and menu items after: of two controls of one
  // name on one tab, the one pressed directly stands for the command.
  const rank = (control: PdfRibbonDrawnControl) =>
    control.menu ? 2 : control.testId.endsWith("-menu") ? 1 : 0;
  const ordered = drawn
    .map((control, index) => ({ control, index }))
    .sort((a, b) => rank(a.control) - rank(b.control) || a.index - b.index)
    .map((entry) => entry.control);
  for (const control of ordered) {
    if (!isCommand(control) || byId.has(control.testId)) continue;
    const key = LEADING_KEY.exec(control.label.trim())?.[0];
    if (!key || !hasKey(key)) continue;
    if (byName.has(key)) continue;
    byName.set(key, control.testId);
    byId.set(control.testId, {
      id: control.testId,
      labelKey: key,
      tab: control.tab,
      ...(control.group ? { group: control.group } : {}),
      ...(control.menu ? { menu: control.menu } : {}),
    });
  }
  // In the order the Ribbon draws them.
  const order = new Map(drawn.map((control, index) => [control.testId, index]));
  return [...byId.values()].sort((a, b) => (order.get(a.id) ?? 0) - (order.get(b.id) ?? 0));
}

const nextFrame = () =>
  new Promise<void>((resolve) => {
    if (typeof window.requestAnimationFrame === "function") window.requestAnimationFrame(() => resolve());
    else window.setTimeout(resolve, 16);
  });

const shown = (element: Element | null): element is HTMLElement =>
  element instanceof HTMLElement && element.isConnected && element.getClientRects().length > 0;

const byTestId = (scope: ParentNode, id: string) =>
  scope.querySelector<HTMLElement>(`[data-testid="${CSS.escape(id)}"]`);

/** The control `id` once it is drawn (within `root`, else in a menu or a
 * group's panel the page portals), or null after `frames` frames. */
async function drawn(root: HTMLElement, id: string, frames = 30): Promise<HTMLElement | null> {
  for (let frame = 0; frame < frames; frame += 1) {
    const found = byTestId(root, id) ?? byTestId(document, id);
    if (shown(found)) return found;
    await nextFrame();
  }
  return null;
}

/** Opens a menu trigger as a pointer does (Radix opens on pointer down). */
function openMenu(trigger: HTMLElement): void {
  trigger.focus({ preventScroll: true });
  const init = { bubbles: true, cancelable: true, button: 0, pointerType: "mouse" } as const;
  trigger.dispatchEvent(
    typeof PointerEvent === "function" ? new PointerEvent("pointerdown", init) : new MouseEvent("pointerdown", init),
  );
}

/** Presses a control as a person does: a menu trigger opens its menu, a
 * disabled one takes the focus (its reason is its tooltip), any other runs. */
function press(control: HTMLElement): void {
  if (control.getAttribute("aria-haspopup") === "menu" && control.getAttribute("aria-expanded") !== "true") {
    openMenu(control);
    return;
  }
  if ((control as HTMLButtonElement).disabled || control.getAttribute("aria-disabled") === "true") {
    control.focus({ preventScroll: true });
    return;
  }
  control.click();
}

/**
 * Runs `entry` on the Ribbon under `root`: its tab chosen, its group
 * unfolded when folded, its menu opened, the control pressed. False when the
 * Ribbon no longer draws it here.
 */
export async function runPdfRibbonCommand(root: HTMLElement, entry: PdfRibbonCommandEntry): Promise<boolean> {
  if (entry.tab) {
    const tab = byTestId(root, `pdf-ribbon-tab-${entry.tab}`);
    if (!tab) return false;
    if (tab.getAttribute("aria-selected") !== "true") tab.click();
    // The new tab draws, then the Ribbon folds what does not fit.
    for (let frame = 0; frame < 3; frame += 1) await nextFrame();
  }
  const reach = async (id: string): Promise<HTMLElement | null> => {
    const direct = await drawn(root, id, 3);
    if (direct) return direct;
    if (entry.group) {
      // Folded, the group is one button that opens it in a panel.
      const group = root.querySelector<HTMLElement>(
        `[data-pdf-ribbon-collapsible="${CSS.escape(entry.group)}"][data-pdf-ribbon-collapsed="true"]`);
      const unfold = group?.querySelector<HTMLElement>("[data-testid$='-collapsed'], button[aria-expanded]") ?? null;
      if (shown(unfold)) {
        if (unfold.getAttribute("aria-expanded") !== "true") unfold.click();
        return drawn(root, id);
      }
    }
    return drawn(root, id);
  };
  if (entry.menu) {
    const trigger = await reach(entry.menu);
    if (!trigger) return false;
    if (trigger.getAttribute("aria-expanded") !== "true") openMenu(trigger);
    const item = await drawn(root, entry.id);
    if (!item) return false;
    press(item);
    return true;
  }
  const control = await reach(entry.id);
  if (!control) return false;
  press(control);
  return true;
}
