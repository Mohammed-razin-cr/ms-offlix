/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/**
 * The presenter console's slide pictures (the current and next slide drawn as
 * images), one per slide id. A slide edited during the show is a new object:
 * its old picture is let go (and its object URL revoked) when the new version
 * is asked for, so a show holds one picture and one slide version per slide,
 * not every version the deck went through while the console was open.
 */
export interface PresenterPictureFailure {
  readonly code: string;
  readonly tries: number;
  readonly retryAt: number;
}

export class PresenterSlidePictures<S extends { readonly id: string }> {
  readonly #pictures = new Map<string, { slide: S; url: string | null }>();
  readonly #failures = new Map<string, { slide: S; failure: PresenterPictureFailure }>();
  readonly #revoke: (url: string) => void;

  constructor(revoke: (url: string) => void) {
    this.#revoke = revoke;
  }

  /** This version's picture: a URL, null while it is drawn, undefined when not asked for. */
  picture(slide: S): string | null | undefined {
    const held = this.#pictures.get(slide.id);
    return held && held.slide === slide ? held.url : undefined;
  }

  /** Marks this version as being drawn (null) or drawn (its URL); an older
   * version of the slide, and its picture, are let go. */
  setPicture(slide: S, url: string | null): void {
    const held = this.#pictures.get(slide.id);
    if (held && held.url && held.url !== url) this.#revoke(held.url);
    this.#pictures.set(slide.id, { slide, url });
  }

  /** Forgets this version's picture in the drawing (a failed one). */
  deletePicture(slide: S): void {
    if (this.#pictures.get(slide.id)?.slide === slide) this.#dropPicture(slide.id);
  }

  failure(slide: S): PresenterPictureFailure | undefined {
    const held = this.#failures.get(slide.id);
    return held && held.slide === slide ? held.failure : undefined;
  }

  /** Why this version has no picture; an older version's reason is let go. */
  setFailure(slide: S, failure: PresenterPictureFailure): void {
    this.#failures.set(slide.id, { slide, failure });
  }

  clearFailure(slide: S): void {
    if (this.#failures.get(slide.id)?.slide === slide) this.#failures.delete(slide.id);
  }

  /** Lets an older version's failure go (a newer one is drawn afresh). */
  clearFailureOf(id: string): void {
    this.#failures.delete(id);
  }

  /** Lets every picture go (the console closed, or the deck's look changed). */
  reset(): void {
    for (const { url } of this.#pictures.values()) if (url) this.#revoke(url);
    this.#pictures.clear();
    this.#failures.clear();
  }

  /** Whether this object (any version of a slide) is still held. */
  holds(slide: S): boolean {
    return this.#pictures.get(slide.id)?.slide === slide || this.#failures.get(slide.id)?.slide === slide;
  }

  get size(): number {
    return this.#pictures.size + this.#failures.size;
  }

  #dropPicture(id: string): void {
    const held = this.#pictures.get(id);
    if (held?.url) this.#revoke(held.url);
    this.#pictures.delete(id);
  }
}
