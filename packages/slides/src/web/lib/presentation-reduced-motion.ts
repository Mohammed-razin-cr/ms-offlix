/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * Reduced motion while a deck is PLAYED (the system's "Reduce motion" / prefers-reduced-motion): every place
 * that plays a slide -- the slideshow, the editor's animation Preview, the Transitions tab's Preview -- plays the
 * projection made here instead of the slide as saved. The saved deck, its PPTX export and its video export are
 * never changed: this is a view of the slide, built for one playback.
 *
 *  - a transition plays as a Fade (with its own duration); none and Cut stay as they are;
 *  - an entrance effect plays as Fade, an exit effect as Fade Out;
 *  - an emphasis effect and a motion path skip to their end state (no movement, the result shown at once);
 *  - a media effect (Play / Pause) is left as it is.
 */
import { useEffect, useState } from "react";

import { presentationAnimationEffect, type TimelineStep } from "@mrnote/core/web/lib/presentation-anim-timeline.ts";
import { normalizeSlideTransition } from "@mrnote/core/web/lib/presentation-transitions.ts";
import { REDUCE_MOTION_ATTRIBUTE, reducedMotionNow } from "@mrnote/core/web/lib/reduce-motion.ts";

/**
 * Whether motion is to be reduced now -- the product's one check (lib/reduce-motion): the in-app setting or the
 * system's prefers-reduced-motion -- kept current while the component is mounted (either can change mid-show).
 */
export function usePrefersReducedMotion(): boolean {
  const [reduced, setReduced] = useState(reducedMotionNow);
  useEffect(() => {
    if (typeof window === "undefined") return undefined;
    const update = () => setReduced(reducedMotionNow());
    update();
    const query = typeof window.matchMedia === "function" ? window.matchMedia("(prefers-reduced-motion: reduce)") : null;
    query?.addEventListener?.("change", update);
    const observer = typeof MutationObserver === "function" ? new MutationObserver(update) : null;
    observer?.observe(document.documentElement, { attributes: true, attributeFilter: [REDUCE_MOTION_ATTRIBUTE] });
    return () => {
      query?.removeEventListener?.("change", update);
      observer?.disconnect();
    };
  }, []);
  return reduced;
}

/** ``step`` as a plain fade: the direction and settings of the effect it replaces do not apply to a fade. */
function asPlainFade(step: TimelineStep, animation: "fade" | "fade-out"): TimelineStep {
  const plain: TimelineStep = { ...step, animation };
  delete plain.effectOption;
  delete plain.effectSettings;
  return plain;
}

/** One step as reduced motion plays it (see the module comment). */
export function reducedMotionStep(step: TimelineStep): TimelineStep {
  const category = presentationAnimationEffect(step.animation)?.category;
  if (step.motionPath || step.motionPathNative || category === "emphasis" || step.animation === "pulse" || step.animation === "bounce") {
    return { ...step, durationMs: 0 };
  }
  if (category === "entrance" && step.animation !== "fade") {
    return asPlainFade(step, "fade");
  }
  if (category === "exit" && step.animation !== "fade-out") {
    return asPlainFade(step, "fade-out");
  }
  return step;
}

export function reducedMotionSequence(sequence: readonly TimelineStep[]): TimelineStep[] {
  return sequence.map(reducedMotionStep);
}

type PlayedSlide = {
  transition?: unknown;
  transitionDirection?: unknown;
  animationSequence?: TimelineStep[];
};

/** The slide as reduced motion plays it; the slide itself when nothing in it moves differently. */
export function reducedMotionSlide<T extends PlayedSlide>(slide: T): T {
  const transition = normalizeSlideTransition(slide.transition);
  const fades = transition !== "none" && transition !== "cut";
  const sequence = slide.animationSequence;
  if (!fades && !sequence?.length) return slide;
  const next: T = { ...slide };
  if (fades && transition !== "fade") {
    next.transition = "fade" as T["transition"];
    delete next.transitionDirection;
  }
  if (sequence?.length) next.animationSequence = reducedMotionSequence(sequence);
  return next;
}
