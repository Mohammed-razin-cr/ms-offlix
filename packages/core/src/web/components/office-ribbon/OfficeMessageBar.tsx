"use client";































/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useLayoutEffect, useState, type ReactNode } from "react";
import { createPortal } from "react-dom";
import { CircleAlert, CircleCheck, Info, TriangleAlert, X } from "lucide-react";

import styles from "./OfficeMessageBar.module.css";

export type OfficeMessageBarIntent = "error" | "warning" | "success" | "info";

export interface OfficeMessageBarAction {
  label: string;
  onClick: () => void;
  testId?: string;
  /** Changes nothing on this page (a copy, a download): a read-only page keeps it. */
  readOnlyAllowed?: boolean;
}

export interface OfficeMessageBarProps {
  intent?: OfficeMessageBarIntent;
  /** The message, whole. */
  message: ReactNode;
  /** More of it, after the message (said too, never only in a tooltip). */
  detail?: ReactNode;
  /** What resolves it. */
  action?: OfficeMessageBarAction;
  /** Another way out, after the first. */
  secondaryAction?: OfficeMessageBarAction;
  /** Only a bar that may be closed has a close button. */
  onDismiss?: () => void;
  dismissLabel?: string;
  testId?: string;
}

const ICONS = { error: CircleAlert, warning: TriangleAlert, success: CircleCheck, info: Info } as const;

export function OfficeMessageBar({
  intent = "warning",
  message,
  detail,
  action,
  secondaryAction,
  onDismiss,
  dismissLabel,
  testId,
}: OfficeMessageBarProps) {
  const Icon = ICONS[intent];
  return (
    <div
      className={styles.bar}
      data-office-message-bar="true"
      data-intent={intent}
      role={intent === "error" || intent === "warning" ? "alert" : "status"}
      data-testid={testId}
    >
      <Icon className={styles.icon} size={16} aria-hidden="true" />
      <div className={styles.body}>
        <span className={styles.message}>{message}</span>
        {detail ? <span className={styles.detail}>{detail}</span> : null}
      </div>
      {[action, secondaryAction].map((way, index) => way ? (
        <button
          key={index}
          type="button"
          className={styles.action}
          data-testid={way.testId}
          data-collaboration-readonly-allowed={way.readOnlyAllowed ? "true" : undefined}
          // A press here leaves the editor's selection where it was.
          onMouseDown={(event) => event.preventDefault()}
          onClick={way.onClick}
        >
          {way.label}
        </button>
      ) : null)}
      {onDismiss ? (
        <button
          type="button"
          className={styles.dismiss}
          aria-label={dismissLabel}
          title={dismissLabel}
          onClick={onDismiss}
        >
          <X size={14} aria-hidden="true" />
        </button>
      ) : null}
    </div>
  );
}

/** The ribbon card every editor's ribbon stands in. */
export const OFFICE_RIBBON_CARD_SELECTOR = ".note-editor-office-toolbar";

/** One host per card, the last row of it, kept while any bar uses it. */
const cardHosts = new WeakMap<Element, { host: HTMLElement; users: number }>();

function takeCardHost(card: HTMLElement): { host: HTMLElement; release: () => void } {
  let entry = cardHosts.get(card);
  if (!entry || entry.host.parentElement !== card) {
    const host = document.createElement("div");
    host.className = styles.host;
    host.dataset.officeMessageBarHost = "true";
    card.appendChild(host);
    entry = { host, users: 0 };
    cardHosts.set(card, entry);
  }
  const taken = entry;
  taken.users += 1;
  return {
    host: taken.host,
    release: () => {
      taken.users -= 1;
      if (taken.users > 0) return;
      taken.host.remove();
      if (cardHosts.get(card) === taken) cardHosts.delete(card);
    },
  };
}

/**
 * The bar, under the ribbon of the editor it is rendered in (see above). Until
 * that is known (the first layout) nothing is drawn, so a row that measures
 * itself never sees it.
 */
export function OfficeToolbarMessageBar(props: OfficeMessageBarProps) {
  const [anchor, setAnchor] = useState<HTMLSpanElement | null>(null);
  // undefined: not yet known; null: no ribbon card, stands where it is.
  const [host, setHost] = useState<HTMLElement | null | undefined>(undefined);
  useLayoutEffect(() => {
    if (!anchor) return undefined;
    const card = anchor.closest<HTMLElement>(OFFICE_RIBBON_CARD_SELECTOR);
    if (!card) {
      setHost(null);
      return undefined;
    }
    const taken = takeCardHost(card);
    setHost(taken.host);
    return () => {
      taken.release();
      setHost(undefined);
    };
  }, [anchor]);
  return (
    <>
      <span ref={setAnchor} hidden data-office-message-bar-anchor="true" />
      {host ? createPortal(<OfficeMessageBar {...props} />, host) : host === null ? <OfficeMessageBar {...props} /> : null}
    </>
  );
}
