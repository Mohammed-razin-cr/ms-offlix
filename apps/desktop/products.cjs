/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// The desktop build and installer share this identity. The component's
// internal "office" surface ID remains part of the upstream bridge contract.

const OPEN_BUILD = Object.freeze({
  // the office surface's behaviour (src/classic/surface.ts, main.ts)
  id: "office",
  productName: "ms-Offlix",
  runtimeName: "ms-Offlix",
  displayName: Object.freeze({ en: "ms-Offlix", zh: "ms-Offlix" }),
  appId: "io.github.mohammedrazincr.offlix",
  packageName: "ms-offlix-desktop",
  protocol: "ms-offlix",
  connectApp: "office-oss",
  progIdPrefix: "MsOfflix.",
  registeredApp: "ms-Offlix",
  artifactPrefix: "ms-Offlix",
  iconDir: "build",
  splash: "assets/classic-splash.html",
  defaultFeed: "",
  feedEnv: "",
  betaChannel: false,
  store: false,
  takesDefaults: false,
  surface: "office",
  homeRoute: "/app/recent",
  openRoute: "/open?source=desktop",
  // what the local web app recognises the desktop app by
  userAgent: "MROffice",
  aiFolder: "ms-Offlix AI",
  copyright: "ms-Offlix is maintained by Mohammed-razin-cr. See NOTICE.md for copyright and attribution.",
});

const PRODUCTS = Object.freeze({ office: OPEN_BUILD });
const PRODUCT_IDS = Object.freeze(Object.keys(PRODUCTS));

/** This build has one product, whatever is asked for. */
function productOf() {
  return OPEN_BUILD;
}

module.exports = { PRODUCTS, PRODUCT_IDS, productOf };
