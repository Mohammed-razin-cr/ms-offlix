/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
const EDGE_PX = 8;
const EASE = "180ms cubic-bezier(0.22, 1, 0.36, 1)";

type Kind = "top" | "flex" | "auto";

function establishesContainingBlock(style: CSSStyleDeclaration): boolean {
  return (
    (style.transform !== "" && style.transform !== "none") ||
    (Boolean(style.translate) && style.translate !== "none") ||
    (style.perspective !== "" && style.perspective !== "none") ||
    (style.filter !== "" && style.filter !== "none") ||
    /\b(paint|layout|strict|content)\b/.test(style.contain || "") ||
    /\b(transform|perspective|filter)\b/.test(style.willChange || "")
  );
}

/** The height of the box a fixed element's `top` percentage is taken from. */
function containingHeight(element: HTMLElement): number {
  for (let node = element.parentElement; node && node !== document.documentElement; node = node.parentElement) {
    if (establishesContainingBlock(getComputedStyle(node))) return node.clientHeight;
  }
  return window.innerHeight;
}

const px = (value: string) => Number.parseFloat(value);
const near = (a: number, b: number) => Number.isFinite(a) && Number.isFinite(b) && Math.abs(a - b) <= 1;

/** How the element is centred vertically, if it is in a way known here. */
export function centringOf(element: HTMLElement): Kind | null {
  const style = getComputedStyle(element);
  if (style.translate && style.translate !== "none") return null;
  if (style.position === "fixed" || style.position === "absolute") {
    const room = style.position === "fixed" ? containingHeight(element) : (element.offsetParent as HTMLElement | null)?.clientHeight ?? 0;
    if (room > 0 && near(px(style.top), room / 2)) return "top";
    // inset top and bottom, both margins auto (resolved to the same length by a browser)
    const autoMargins =
      (style.marginTop === "auto" && style.marginBottom === "auto") || (near(px(style.marginTop), px(style.marginBottom)) && px(style.marginTop) > 0);
    return near(px(style.top), 0) && near(px(style.bottom), 0) && autoMargins ? "auto" : null;
  }
  const parent = element.parentElement;
  if (!parent || parent.children.length !== 1) return null;
  const box = getComputedStyle(parent);
  if (box.position !== "fixed") return null;
  if (box.display === "flex" && box.flexDirection.startsWith("column")) return box.justifyContent === "center" ? "flex" : null;
  if (box.display !== "flex" && box.display !== "grid") return null;
  return box.alignItems === "center" && ["", "auto", "normal", "center"].includes(style.alignSelf) ? "flex" : null;
}

/** Hold a centred layer's top edge while its height changes; returns the release. */
export function holdCentredTop(element: HTMLElement): () => void {
  if (typeof window === "undefined" || typeof ResizeObserver !== "function") return () => undefined;
  let kind: Kind | null = null;
  let height = 0;
  // the top edge as laid out within its containing box (no transform, no animation): what is held
  let top = 0;
  let frozen = false;
  // only what this hold wrote is taken back (a caller's own inline style stays)
  const written = new Set<string>();
  const write = (name: string, value: string) => {
    written.add(name);
    element.style.setProperty(name, value);
  };
  const glideOf = (property: string) => {
    // the element's own transitions, without a glide written before, with this one added
    if (written.delete("transition")) element.style.removeProperty("transition");
    return withGlide(element, property);
  };
  const layoutTop = (h: number) => (kind === "top" ? element.offsetTop - h / 2 : element.offsetTop);
  const room = () => (kind === "flex" ? element.parentElement?.clientHeight ?? 0 : containingHeight(element));
  const start = () => {
    for (const name of written) element.style.removeProperty(name);
    written.clear();
    frozen = false;
    kind = centringOf(element);
    if (!kind) return;
    height = element.offsetHeight;
    top = layoutTop(height);
  };
  /** Put the top edge at `top` by the kind's own means; `glide` eases it there. */
  const place = (next: number, glide: boolean) => {
    if (kind === "top") {
      if (glide) write("transition", glideOf("translate"));
      write("translate", `0 ${top - layoutTop(next)}px`);
      return;
    }
    if (glide) write("transition", glideOf("margin-top"));
    if (kind === "auto") {
      write("margin-top", `${top - px(getComputedStyle(element).top)}px`);
      write("margin-bottom", "auto");
    } else {
      const box = getComputedStyle(element.parentElement as HTMLElement);
      if (box.display === "flex" && box.flexDirection.startsWith("column")) write("margin-bottom", "auto");
      else write("align-self", "flex-start");
      write("margin-top", `${top - (px(box.paddingTop) || 0)}px`);
    }
    frozen = true;
  };
  const follow = () => {
    if (!kind) return;
    const next = element.offsetHeight;
    if (next === height) return;
    height = next;
    let glide = false;
    const space = room();
    if (top + next > space - EDGE_PX) {
      // past the bottom: up just enough, gliding
      top = Math.max(EDGE_PX, space - EDGE_PX - next);
      glide = true;
    }
    // a frozen margin keeps the top by itself; a translate is re-measured every time
    if (kind === "top" || !frozen || glide) place(next, glide);
  };
  start();
  const observer = new ResizeObserver(follow);
  observer.observe(element);
  const recentre = () => start();
  const settled = (event: TransitionEvent) => {
    if (event.target === element && (event.propertyName === "translate" || event.propertyName === "margin-top") && written.delete("transition")) {
      element.style.removeProperty("transition");
    }
  };
  window.addEventListener("resize", recentre);
  element.addEventListener("transitionend", settled);
  return () => {
    observer.disconnect();
    window.removeEventListener("resize", recentre);
    element.removeEventListener("transitionend", settled);
  };
}

/** The element's own transitions with an ease of `property` added. */
function withGlide(element: HTMLElement, property: string): string {
  const own = getComputedStyle(element).transition;
  return own && !/^all 0s/.test(own) && own !== "none" ? `${own}, ${property} ${EASE}` : `${property} ${EASE}`;
}

/**
 * A callback ref holding the element's top while it is mounted. One hold per node: a ref detached and attached
 * again to the same node within one commit (a caller's new ref function) keeps the hold instead of centring the
 * node again.
 */
export function heldCentredTopRef(): (node: HTMLElement | null) => void {
  let release: (() => void) | null = null;
  let current: HTMLElement | null = null;
  let pending = false;
  return (node) => {
    if (node === current) {
      pending = false;
      return;
    }
    if (node === null) {
      // released after the commit unless the same node comes back in it
      pending = true;
      queueMicrotask(() => {
        if (!pending) return;
        pending = false;
        release?.();
        release = null;
        current = null;
      });
      return;
    }
    pending = false;
    release?.();
    current = node;
    release = holdCentredTop(node);
  };
}
