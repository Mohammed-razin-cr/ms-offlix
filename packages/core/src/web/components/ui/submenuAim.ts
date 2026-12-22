/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
export interface AimPoint {
  readonly x: number;
  readonly y: number;
}

export interface AimRect {
  readonly left: number;
  readonly top: number;
  readonly right: number;
  readonly bottom: number;
}

/** How long the pointer may rest inside the triangle before the row under it takes over. */
export const AIM_REST_MS = 300;
/** The triangle's tip sits this far behind the point the pointer left the row at. */
const TIP_BACK = 6;
/** The submenu's box is taken this much larger (it is still growing in for its first frames). */
const PANEL_SLACK = 4;

/**
 * The region the pointer may cross on its way from `exit` to the submenu
 * `panel`: the triangle from `exit` to the panel's near edge joined with the
 * panel. Null when the panel has no box yet (nothing to aim at).
 */
export function submenuAimPolygon(exit: AimPoint, panel: AimRect): AimPoint[] | null {
  if (!(panel.right > panel.left) || !(panel.bottom > panel.top)) return null;
  const top = panel.top - PANEL_SLACK;
  const bottom = panel.bottom + PANEL_SLACK;
  // The submenu opens beside the menu, on either side (flipped at a window's edge, or under rtl).
  const toRight = (panel.left + panel.right) / 2 >= exit.x;
  const near = toRight ? panel.left - PANEL_SLACK : panel.right + PANEL_SLACK;
  const far = toRight ? panel.right + PANEL_SLACK : panel.left - PANEL_SLACK;
  const tip = { x: exit.x + (toRight ? -TIP_BACK : TIP_BACK), y: exit.y };
  return [tip, { x: near, y: top }, { x: far, y: top }, { x: far, y: bottom }, { x: near, y: bottom }];
}

/** Even-odd test: is the point inside the polygon? */
export function pointInPolygon(point: AimPoint, polygon: readonly AimPoint[]): boolean {
  let inside = false;
  for (let i = 0, j = polygon.length - 1; i < polygon.length; j = i, i += 1) {
    const a = polygon[i]!;
    const b = polygon[j]!;
    if ((a.y > point.y) !== (b.y > point.y)
      && point.x < ((b.x - a.x) * (point.y - a.y)) / (b.y - a.y) + a.x) inside = !inside;
  }
  return inside;
}

export interface SubmenuAim {
  /** The pointer left the open submenu's trigger at `exit`; `panel` is the submenu's box. */
  arm(exit: AimPoint, panel: AimRect): void;
  /** The pointer entered a row (`key`) that would take over (`run`): run now, or note it while aiming. */
  enter(key: unknown, point: AimPoint, run: () => void): void;
  /** The pointer left a row: a noted row it left no longer takes over. */
  leave(key: unknown): void;
  /** The pointer moved: out of the triangle, the noted row takes over at once; inside it, the rest restarts. */
  move(point: AimPoint): void;
  /** Stop aiming (the submenu closed or the menu went); a noted row is dropped. */
  disarm(): void;
  readonly aiming: boolean;
}

export function createSubmenuAim(options: {
  readonly restMs?: number;
  readonly setTimer?: (run: () => void, ms: number) => unknown;
  readonly clearTimer?: (handle: unknown) => void;
} = {}): SubmenuAim {
  const restMs = options.restMs ?? AIM_REST_MS;
  const setTimer = options.setTimer ?? ((run, ms) => setTimeout(run, ms));
  const clearTimer = options.clearTimer ?? ((handle) => clearTimeout(handle as ReturnType<typeof setTimeout>));
  let polygon: AimPoint[] | null = null;
  let panel: AimRect | null = null;
  let pending: { key: unknown; run: () => void } | null = null;
  let timer: unknown = null;

  const stopTimer = () => {
    if (timer !== null) clearTimer(timer);
    timer = null;
  };
  const settle = () => {
    const noted = pending;
    polygon = null;
    panel = null;
    pending = null;
    stopTimer();
    noted?.run();
  };
  const rest = () => {
    stopTimer();
    timer = setTimer(settle, restMs);
  };

  return {
    get aiming() {
      return polygon !== null;
    },
    arm(exit, box) {
      polygon = submenuAimPolygon(exit, box);
      panel = polygon ? box : null;
      pending = null;
      if (polygon) rest();
      else stopTimer();
    },
    enter(key, point, run) {
      if (polygon && pointInPolygon(point, polygon)) {
        pending = { key, run };
        rest();
        return;
      }
      polygon = null;
      panel = null;
      pending = null;
      stopTimer();
      run();
    },
    leave(key) {
      if (pending?.key === key) pending = null;
    },
    move(point) {
      if (!polygon) return;
      if (panel && point.x >= panel.left && point.x <= panel.right && point.y >= panel.top && point.y <= panel.bottom) {
        // in the submenu: what it crossed on the way is forgotten
        polygon = null;
        panel = null;
        pending = null;
        stopTimer();
        return;
      }
      if (!pointInPolygon(point, polygon)) settle();
      else rest();
    },
    disarm() {
      polygon = null;
      panel = null;
      pending = null;
      stopTimer();
    },
  };
}
