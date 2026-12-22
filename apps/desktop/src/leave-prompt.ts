/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
/** What the shell does with one will-prevent-unload. */
export type LeaveVerdict =
  /** Go ahead now: event.preventDefault(). */
  | "leave"
  /** Stay now; the person is asked on the window (or already is). */
  | "asking"
  /** Nothing recorded to replay: ask the old way, at once. */
  | "unknown";

interface Expected {
  readonly replay: () => void;
  readonly at: number;
}

export interface LeavePromptsOptions {
  /** The question on the page's window; true = Leave. */
  ask(contentsId: number): Promise<boolean>;
  /** The unload was refused for now (the person is asked): a close or a quit under way is off. */
  stayed?(contentsId: number): void;
  now?(): number;
  /** How long a recorded cause stands (a busy page can take seconds to run its beforeunload). */
  expectMs?: number;
}

export class LeavePrompts {
  private readonly expected = new Map<number, Expected>();
  private readonly asking = new Set<number>();
  private readonly allowed = new Map<number, number>();
  private readonly ask: LeavePromptsOptions["ask"];
  private readonly stayed: NonNullable<LeavePromptsOptions["stayed"]>;
  private readonly now: () => number;
  private readonly expectMs: number;

  constructor(options: LeavePromptsOptions) {
    this.ask = options.ask;
    this.stayed = options.stayed ?? (() => undefined);
    this.now = options.now ?? Date.now;
    this.expectMs = options.expectMs ?? 60_000;
  }

  /** What is about to unload this page; replayed when the person chooses Leave. */
  expect(contentsId: number, replay: () => void): void {
    this.expected.set(contentsId, { replay, at: this.now() });
  }

  /** The recorded cause is over (its load finished or failed). */
  settled(contentsId: number, replay?: () => void): void {
    const expected = this.expected.get(contentsId);
    if (expected && (!replay || expected.replay === replay)) this.expected.delete(contentsId);
  }

  /** Whether the person is being asked about this page now. */
  isAsking(contentsId: number): boolean {
    return this.asking.has(contentsId);
  }

  /** will-prevent-unload of this page. */
  preventUnload(contentsId: number): LeaveVerdict {
    const allowedAt = this.allowed.get(contentsId);
    this.allowed.delete(contentsId);
    // The unload the person chose Leave for (its replay): it goes.
    if (allowedAt !== undefined && this.now() - allowedAt <= this.expectMs) return "leave";
    const expected = this.expected.get(contentsId);
    this.expected.delete(contentsId);
    if (this.asking.has(contentsId)) {
      // Asked already (a second close while the sheet is up): the answer
      // decides; this one stays.
      this.stayed(contentsId);
      return "asking";
    }
    if (!expected || this.now() - expected.at > this.expectMs) return "unknown";
    this.stayed(contentsId);
    this.asking.add(contentsId);
    void Promise.resolve()
      .then(() => this.ask(contentsId))
      .catch(() => false)
      .then((leave) => {
        this.asking.delete(contentsId);
        if (!leave) return;
        this.allowed.set(contentsId, this.now());
        try {
          expected.replay();
        } catch {
          this.allowed.delete(contentsId);
        }
      });
    return "asking";
  }

  /** A new page committed in this window (did-navigate): a Leave given for
   * the one before it does not let this one go without asking. */
  committed(contentsId: number): void {
    this.allowed.delete(contentsId);
  }

  /** The page is gone. */
  forget(contentsId: number): void {
    this.expected.delete(contentsId);
    this.asking.delete(contentsId);
    this.allowed.delete(contentsId);
  }
}
