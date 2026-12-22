#!/usr/bin/env node
/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
// The smoke test of a built playground (npm run build first):
//
//   node scripts/smoke.mjs [--port 5188] [--no-browser]
//
// It serves apps/playground/dist and checks that the page and every script
// and stylesheet it names load. With Playwright installed (npm i -D
// playwright && npx playwright install chromium) it then opens the page in
// Chromium and, for each editor that makes new files, creates one, types
// into it where the editor takes text, saves it (the download) and opens
// the saved file again; any page error fails the run.

import { createServer } from "node:http";
import { createReadStream, existsSync, statSync } from "node:fs";
import { extname, join, normalize, resolve } from "node:path";
import { mkdtempSync, readFileSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { fileURLToPath } from "node:url";

const ROOT = fileURLToPath(new URL("..", import.meta.url));
const DIST = join(ROOT, "apps/playground/dist");
const argv = process.argv.slice(2);
const port = Number(argv[argv.indexOf("--port") + 1]) || 5188;

if (!existsSync(join(DIST, "index.html"))) {
  console.error("apps/playground/dist/index.html is missing: run npm run build first");
  process.exit(2);
}

const TYPES = { ".html": "text/html", ".js": "text/javascript", ".mjs": "text/javascript", ".css": "text/css", ".json": "application/json", ".wasm": "application/wasm", ".svg": "image/svg+xml", ".png": "image/png", ".woff2": "font/woff2", ".woff": "font/woff", ".ttf": "font/ttf", ".otf": "font/otf", ".map": "application/json", ".bcmap": "application/octet-stream" };

const server = createServer((request, response) => {
  const url = new URL(request.url ?? "/", "http://localhost");
  let path = normalize(decodeURIComponent(url.pathname)).replace(/^(\.\.[/\\])+/, "");
  let file = join(DIST, path);
  if (!file.startsWith(DIST)) {
    response.writeHead(403).end();
    return;
  }
  if (!existsSync(file) || statSync(file).isDirectory()) file = existsSync(join(file, "index.html")) ? join(file, "index.html") : join(DIST, "index.html");
  response.writeHead(200, { "Content-Type": TYPES[extname(file)] ?? "application/octet-stream" });
  createReadStream(file).pipe(response);
});
await new Promise((done) => server.listen(port, "127.0.0.1", done));
const base = `http://localhost:${port}`;
const failures = [];

try {
  // 1. the page and everything it names
  const page = await fetch(`${base}/`);
  if (!page.ok) failures.push(`GET / answered ${page.status}`);
  const html = await page.text();
  const assets = [...html.matchAll(/(?:src|href)="(\/[^"]+\.(?:js|css))"/g)].map((match) => match[1]);
  if (!assets.length) failures.push("index.html names no script");
  for (const asset of assets) {
    const answer = await fetch(`${base}${asset}`);
    if (!answer.ok) failures.push(`GET ${asset} answered ${answer.status}`);
  }
  console.log(`page: ${assets.length} assets load`);

  // 2. the editors, in a browser
  let playwright = null;
  if (!argv.includes("--no-browser")) {
    try {
      playwright = await import("playwright");
    } catch {
      console.log("browser: skipped (playwright is not installed)");
    }
  }
  if (playwright) {
    const browser = await playwright.chromium.launch({ channel: process.env.PLAYWRIGHT_CHROMIUM_CHANNEL });
    const context = await browser.newContext({ acceptDownloads: true, viewport: { width: 1400, height: 900 } });
    const tab = await context.newPage();
    const errors = [];
    tab.on("pageerror", (error) => errors.push(String(error?.stack ?? error).slice(0, 400)));
    await tab.goto(`${base}/`, { waitUntil: "load" });
    const home = tab.getByRole("button", { name: "ms-Offlix home" });
    await tab.getByRole("heading", { name: "Your workspace" }).waitFor({ timeout: 60_000 });
    await tab.waitForFunction(() => {
      const logo = document.querySelector(".pg-brand-mark");
      return logo instanceof HTMLImageElement && logo.complete && logo.naturalWidth === 128;
    });
    const eagerEditorAssets = await tab.evaluate(() => performance.getEntriesByType("resource")
      .map((entry) => new URL(entry.name).pathname)
      .filter((path) => /\/assets\/(EditorRuntime|console-notebooks)-/.test(path)));
    if (eagerEditorAssets.length) failures.push("Home eagerly loaded editor resources: " + eagerEditorAssets.join(", "));
    await tab.locator('.pg-bar input[type="file"]').first().setInputFiles([
      { name: "batch.html", mimeType: "text/html", buffer: Buffer.from("<p>Batch document</p>") },
      { name: "batch.csv", mimeType: "text/csv", buffer: Buffer.from("Name,Amount\nSample,5") },
      { name: "batch.py", mimeType: "text/plain", buffer: Buffer.from("print(42)\n") },
    ]);
    await tab.locator(".pg-editor:not([hidden]) .cm-content").waitFor({ timeout: 60000 });
    if (await tab.locator(".pg-editor[hidden] > *").count()) failures.push("Unvisited background editors were mounted");
    await tab.getByRole("tab", { name: "batch.html" }).click();
    await tab.locator(".pg-editor:not([hidden]) .ProseMirror").first().waitFor({ timeout: 60000 });
    await tab.getByRole("tab", { name: "batch.csv" }).click();
    const batchSheet = tab.locator(".pg-editor:not([hidden])");
    const batchCell = batchSheet.locator('[role="gridcell"], .spreadsheet-grid, canvas').first();
    await batchCell.waitFor({ timeout: 60000 });
    const batchBox = await batchCell.boundingBox();
    if (!batchBox) throw new Error("Cannot find the CSV grid");
    await tab.mouse.click(batchBox.x + 40, batchBox.y + 10);
    for (const entry of ["6", "7", "=A1*A2"]) {
      await tab.keyboard.type(entry);
      await tab.keyboard.press("Enter");
    }
    await tab.waitForFunction(() => document.querySelector(".pg-editor:not([hidden])")?.innerText.split(/\s+/).includes("42"));
    await tab.locator("body").press("Escape");
    const [csvDownload] = await Promise.all([
      tab.waitForEvent("download"),
      tab.locator(".pg-bar").getByRole("button", { name: "Save", exact: true }).click(),
    ]);
    const csvContents = readFileSync(await csvDownload.path(), "utf8");
    if (!/42(?:,|\r?\n)/.test(csvContents) || csvContents.includes("=A1*A2")) failures.push("CSV Save did not retain the calculated formula value");
    console.log("browser: CSV saves calculated values");
    await tab.getByRole("tab", { name: "batch.py" }).click();
    await tab.locator(".pg-editor:not([hidden]) .cm-content").waitFor();
    if (await tab.locator(".pg-editor[hidden] .ProseMirror").count() === 0) failures.push("A visited editor was unmounted when switching tabs");
    for (const name of ["batch.html", "batch.csv", "batch.py"]) {
      await tab.getByRole("button", { name: "Close " + name, exact: true }).click();
    }
    await tab.getByRole("heading", { name: "Your workspace" }).waitFor();
    console.log("browser: batch opening initializes only the selected editor and preserves previously visited editors");
    const creators = await tab.getByRole("button", { name: /^New / }).evaluateAll((buttons) =>
      buttons.map((button) => button.getAttribute("aria-label")),
    );
    console.log(`browser: editors that make new files: ${creators.join(", ") || "none"}`);
    if (!creators.length) failures.push("the playground offers no editor to create a file with");
    const downloads = mkdtempSync(join(tmpdir(), "mrnote-smoke-"));
    for (const label of creators) {
      const before = errors.length;
      await home.click();
      await tab.getByRole("button", { name: label, exact: true }).click();
      const editor = tab.locator(".pg-editor:not([hidden])");
      await editor.waitFor({ timeout: 60_000 });
      // wait for the editor to draw (its loading line goes)
      await tab.waitForFunction(() => !document.querySelector(".pg-editor:not([hidden]) .pg-loading"), null, { timeout: 120_000 });
      await tab.waitForTimeout(1500);
      if (/spreadsheet/i.test(label)) {
        // a formula is calculated in the browser: 6 * 7 in A3
        const cell = editor.locator('[role="gridcell"], .spreadsheet-grid, canvas').first();
        const box = await cell.boundingBox().catch(() => null);
        if (box) await tab.mouse.click(box.x + 40, box.y + 10);
        for (const entry of ["6", "7", "=A1*A2"]) {
          await tab.keyboard.type(entry);
          await tab.keyboard.press("Enter");
        }
        await tab.waitForTimeout(1500);
        if (!(await editor.innerText()).split(/\s+/).includes("42")) failures.push(`${label}: =A1*A2 over 6 and 7 did not show 42`);
        else console.log(`browser: ${label}: arithmetic between cells calculated (=A1*A2 over 6 and 7 is 42)`);
      } else {
        const isCode = /code/i.test(label);
        const text = editor.locator(isCode ? ".cm-content" : "[contenteditable=true], textarea").first();
        if (isCode || await text.count()) {
          if (isCode) await text.click({ timeout: 15_000 });
          else await text.click({ timeout: 10_000 }).catch(() => {});
          await tab.keyboard.type("Smoke test 123", { delay: 5 });
        }
      }
      // the playground's own Save (the editor may hold focus in a field)
      await tab.locator("body").press("Escape").catch(() => {});
      // an editor hands the playground its saver once it has loaded: ask again
      // while it says it has nothing to save yet
      let download = null;
      for (let attempt = 0; attempt < 15 && !download; attempt += 1) {
        const waiting = tab.waitForEvent("download", { timeout: attempt < 14 ? 4_000 : 60_000 }).catch(() => null);
        await tab.locator(".pg-bar").getByRole("button", { name: "Save", exact: true }).click();
        download = await waiting;
        if (!download && !/nothing to save yet/.test((await tab.locator(".pg-notice").allTextContents()).join(" "))) break;
      }
      if (!download) {
        failures.push(`${label}: Save gave no file (${(await tab.locator(".pg-notice").allTextContents()).join(" ") || "no notice"})`);
        continue;
      }
      const saved = join(downloads, download.suggestedFilename());
      await download.saveAs(saved);
      const size = statSync(saved).size;
      if (!size) failures.push(`${label}: the saved file is empty`);
      // open what was saved
      await tab.locator('.pg-bar input[type="file"]').first().setInputFiles(saved);
      await tab.waitForTimeout(2000);
      const notice = (await tab.locator(".pg-notice").allTextContents()).join(" ");
      if (/No editor here opens|not an MR Note|error/i.test(notice)) failures.push(`${label}: reopening ${download.suggestedFilename()}: ${notice}`);
      console.log(`browser: ${label}: saved ${download.suggestedFilename()} (${size} bytes) and opened it again`);
      if (errors.length > before) failures.push(`${label}: page errors:\n    ${errors.slice(before).join("\n    ")}`);
    }
    // an HTML file opens in the document editor (the code editor takes it too)
    const page = join(downloads, "page.html");
    writeFileSync(page, "<h1>Smoke</h1><p>An HTML page.</p>");
    await tab.locator('.pg-bar input[type="file"]').first().setInputFiles(page);
    await tab.locator(".pg-editor:not([hidden]) .ProseMirror").first().waitFor({ timeout: 60_000 }).then(
      () => console.log("browser: page.html opened in the document editor"),
      () => failures.push("page.html did not open in the document editor"),
    );
    await home.click();
    const search = tab.getByRole("textbox", { name: "Search recent files" });
    const recentHtml = tab.getByRole("button", { name: /^page\.html Documents/ });
    await recentHtml.waitFor();
    await tab.getByRole("button", { name: "Favorite page.html", exact: true }).click();
    await tab.getByRole("button", { name: "Unfavorite page.html", exact: true }).waitFor();
    await tab.reload();
    await recentHtml.waitFor();
    await tab.getByRole("button", { name: "Unfavorite page.html", exact: true }).waitFor();
    await tab.getByRole("button", { name: "Favorites", exact: true }).click();
    if (await tab.locator(".pg-recent-list li").count() !== 1) failures.push("The Favorites filter includes unstarred files");
    await tab.getByRole("button", { name: "Favorites", exact: true }).click();
    await tab.getByLabel("Sort recent files").selectOption("name");
    const sortedNames = await tab.locator(".pg-recent-open strong").allTextContents();
    if (sortedNames[0] !== "page.html") failures.push("The favorited file was not prioritized");
    const unpinnedNames = sortedNames.slice(1);
    const expectedNames = [...unpinnedNames].sort((a, b) => a.localeCompare(b, undefined, { numeric: true }));
    if (JSON.stringify(unpinnedNames) !== JSON.stringify(expectedNames)) failures.push("Recent file name sort failed");
    console.log("browser: favorites persist across reloads, filter correctly, and remain at the top of sorted files");
    await search.fill("no-file-matches-this");
    await tab.getByText("No matching files").waitFor();
    await tab.getByRole("button", { name: "Clear search" }).click();
    await tab.locator(".pg-filter-bar").getByRole("button", { name: "Spreadsheets" }).click();
    await recentHtml.waitFor({ state: "detached" });
    await tab.locator(".pg-filter-bar").getByRole("button", { name: "All files" }).click();
    await recentHtml.waitFor();
    await search.fill("page.html");
    await recentHtml.click();
    await tab.locator(".pg-editor:not([hidden]) .ProseMirror").first().waitFor();
    await home.click();
    if (await search.inputValue() !== "page.html") failures.push("Returning Home cleared the recent-file search");
    await tab.getByRole("button", { name: "Clear search" }).click();
    await tab.getByRole("button", { name: "Unfavorite page.html", exact: true }).waitFor();
    await tab.getByRole("button", { name: "Unfavorite page.html", exact: true }).click();
    await tab.getByRole("button", { name: "Favorite page.html", exact: true }).waitFor();
    await tab.getByRole("button", { name: "Remove page.html from recent files" }).click();
    await recentHtml.waitFor({ state: "detached" });
    console.log("browser: recent files persist across reloads, can be searched, reopened, and removed");

    const dropped = await tab.evaluateHandle(() => {
      const transfer = new DataTransfer();
      transfer.items.add(new File(["print(7)\n"], "dropped.py", { type: "text/plain" }));
      return transfer;
    });
    const workspace = tab.locator(".pg-stage");
    await workspace.dispatchEvent("dragenter", { dataTransfer: dropped });
    await tab.getByText("Drop files to open").waitFor();
    await workspace.dispatchEvent("drop", { dataTransfer: dropped });
    await tab.getByRole("tab", { name: "dropped.py" }).waitFor();
    await tab.waitForFunction(() => document.querySelector(".pg-editor:not([hidden]) .cm-content")?.textContent.includes("print(7)"));
    await home.click();
    console.log("browser: dropping a file opens it in the correct editor");

    const samplePdf = join(downloads, "sample.pdf");
    const sample = await context.newPage();
    await sample.setContent("<h1>ms-Offlix PDF smoke test</h1>");
    await sample.pdf({ path: samplePdf });
    await sample.close();
    const [chooser] = await Promise.all([
      tab.waitForEvent("filechooser"),
      tab.getByRole("button", { name: "Open PDF" }).click(),
    ]);
    await chooser.setFiles(samplePdf);
    await tab.getByRole("tab", { name: "sample.pdf" }).waitFor();
    await tab.locator(".pg-editor:not([hidden]) canvas").first().waitFor({ timeout: 60_000 });
    console.log("browser: the PDF picker opens and renders a PDF");

    await home.click();
    await tab.getByRole("button", { name: "New code file" }).click();
    await tab.locator(".pg-editor:not([hidden]) .cm-content").click();
    const activeCode = tab.getByRole("tab", { selected: true });
    await tab.keyboard.type("print(42)");
    await activeCode.locator(".pg-dirty").waitFor();
    await tab.locator(".pg-bar").getByRole("button", { name: "New", exact: true }).click();
    const newDialog = tab.getByRole("dialog", { name: "Create a new file" });
    await newDialog.getByRole("button", { name: "Document", exact: true }).click();
    await tab.locator(".pg-editor:not([hidden]) .ProseMirror").first().waitFor();
    await tab.getByRole("tab", { name: /untitled\.py/ }).first().click();
    await activeCode.locator(".pg-dirty").waitFor();
    if (!(await tab.locator(".pg-editor:not([hidden]) .cm-content").textContent()).includes("print(42)")) {
      failures.push("Switching between files discarded unsaved code");
    }
    console.log("browser: create-new menu and file switching retain unsaved edits");
    const confirmation = tab.waitForEvent("dialog").then(async (dialog) => {
      if (!dialog.message().includes("without saving")) failures.push("closing a dirty editor did not ask to discard the changes");
      await dialog.dismiss();
    });
    await tab.getByRole("button", { name: "Close untitled.py" }).first().click();
    await confirmation;
    await activeCode.locator(".pg-dirty").waitFor();
    tab.once("dialog", (dialog) => void dialog.accept());
    await tab.getByRole("button", { name: "Close untitled.py" }).first().click();
    await activeCode.locator(".pg-dirty").waitFor({ state: "detached" });
    console.log("browser: closing a dirty code tab asks before discarding edits");

    await home.click();
    await tab.setViewportSize({ width: 390, height: 844 });
    await tab.getByRole("button", { name: "Use dark theme" }).click();
    await tab.reload();
    if (await tab.locator("html").getAttribute("data-theme-mode") !== "dark") failures.push("theme did not persist across reload");
    await tab.getByRole("button", { name: "Help & formats" }).first().click();
    const help = tab.getByRole("dialog");
    await help.getByText("Editor language").waitFor();
    await help.locator(".pg-about-logo").scrollIntoViewIfNeeded();
    await tab.waitForFunction(() => {
      const logo = document.querySelector(".pg-about-logo");
      return logo instanceof HTMLImageElement && logo.complete && logo.naturalWidth === 384;
    });
    if (await help.getByRole("link", { name: "MR Office", exact: true }).getAttribute("href") !== "https://mroffice.ai") {
      failures.push("About is missing the MR Office attribution link");
    }
    if (await tab.evaluate(() => document.documentElement.scrollWidth > window.innerWidth)) failures.push("the mobile workspace overflowed horizontally");
    console.log("browser: the mobile workspace, theme persistence, and format help work");
    if (errors.length) failures.push(`browser page errors:\n    ${errors.join("\n    ")}`);
    writeFileSync(join(downloads, "errors.txt"), errors.join("\n"));

    const desktopTest = await browser.newPage({ viewport: { width: 1400, height: 900 } });
    const desktopErrors = [];
    desktopTest.on("pageerror", (error) => desktopErrors.push(error.message));
    await desktopTest.addInitScript(() => {
      const original = () => ({ handle: "original", name: "native.py", bytes: new TextEncoder().encode("print(1)") });
      let waiting = [original()];
      let notify;
      window.repeatNativeOpen = () => {
        waiting.push(original());
        notify?.();
      };
      window.mrofficeEditorsDesktop = {
        platform: "win32",
        takeOpenFiles: async () => {
          const files = waiting;
          waiting = [];
          return { files, refused: [], commands: [] };
        },
        onFilesWaiting: (listener) => { notify = listener; return () => { notify = undefined; }; },
        onCommand: () => () => {},
        showOpenDialog: async () => {},
        openDropped: async () => 0,
        setEdited: () => {},
        saveFile: async (request) => {
          if (!request.saveAs) throw new Error("Expected Save As");
          window.savedCopy = new TextDecoder().decode(request.bytes);
          return { handle: "copy", name: "copy.py", written: true };
        },
      };
    });
    await desktopTest.goto(base);
    const desktopCode = desktopTest.locator(".pg-editor:not([hidden]) .cm-content");
    await desktopCode.click({ timeout: 60000 });
    await desktopTest.keyboard.press("ControlOrMeta+a");
    await desktopTest.keyboard.insertText("print(99)");
    await desktopTest.locator('[role="tab"][aria-selected="true"] .pg-dirty').waitFor();
    await desktopTest.evaluate(() => window.repeatNativeOpen());
    await desktopTest.waitForTimeout(400);
    if (await desktopTest.getByRole("tab", { name: /^native\.py/ }).count() !== 1) failures.push("Opening the same native file created a duplicate tab");
    if (!(await desktopCode.textContent()).includes("print(99)")) failures.push("Reopening the same native file lost unsaved changes");
    const desktopHome = desktopTest.getByRole("button", { name: "ms-Offlix home" });
    await desktopHome.click();
    await desktopTest.getByRole("button", { name: "Favorite native.py", exact: true }).click();
    await desktopTest.getByRole("button", { name: "Unfavorite native.py", exact: true }).waitFor();
    await desktopTest.getByRole("tab", { name: /^native\.py/ }).click();
    await desktopTest.getByRole("button", { name: "Save As", exact: true }).click();
    await desktopTest.getByRole("tab", { name: "copy.py", exact: true }).waitFor();
    if (await desktopTest.evaluate(() => window.savedCopy) !== "print(99)") failures.push("Save As did not write the edited buffer");
    await desktopHome.click();
    await desktopTest.getByRole("button", { name: "Unfavorite native.py", exact: true }).waitFor();
    await desktopTest.getByRole("button", { name: "Favorite copy.py", exact: true }).waitFor();
    await desktopTest.evaluate(() => window.repeatNativeOpen());
    await desktopTest.getByRole("tab", { name: "native.py", exact: true }).waitFor();
    if (desktopErrors.length) failures.push("desktop bridge test errors: " + desktopErrors.join("; "));
    console.log("browser: duplicate native opens preserve work, and Save As preserves the original recent favorite");
    await desktopTest.close();
    await browser.close();
  }
} finally {
  server.close();
}

if (failures.length) {
  console.error(`smoke failed:\n  ${failures.join("\n  ")}`);
  process.exit(1);
}
console.log("smoke passed");
