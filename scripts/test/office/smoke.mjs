#!/usr/bin/env node
// Exercise the standalone Office converters and actionable ribbon commands.
// Start the built playground on port 5178 before running this script.
import assert from "node:assert/strict";
import { readFileSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { tmpdir } from "node:os";
import { unzipSync, strFromU8 } from "fflate";
import { chromium } from "playwright";

const fixtures = fileURLToPath(new URL("./fixtures", import.meta.url));
const output = process.env.OFFLIX_TEST_OUTPUT || join(tmpdir(), "offlix-office-smoke");
const url = process.env.OFFLIX_TEST_URL || "http://localhost:5178";
mkdirSync(output, { recursive: true });
const browser = await chromium.launch({ channel: process.env.PLAYWRIGHT_CHROMIUM_CHANNEL });
const context = await browser.newContext({ acceptDownloads: true, viewport: { width: 1500, height: 1000 } });
const errors = [];
const failures = [];

async function exercise(label, fn) {
  const page = await context.newPage();
  page.on("pageerror", (error) => errors.push(label + ": " + error.message));
  page.on("console", (message) => {
    if (message.type() === "error" && /TypeError|ReferenceError|RangeError/.test(message.text())) errors.push(label + ": " + message.text().slice(0, 400));
  });
  try {
    await page.goto(url);
    await fn(page);
    console.log("PASS " + label);
  } catch (error) {
    failures.push(label + ": " + error.message);
    await page.screenshot({ path: join(output, label.replace(/\W+/g, "-") + ".png") }).catch(() => {});
    console.error("FAIL " + failures.at(-1));
  } finally {
    await page.close();
  }
}
const editor = (page) => page.locator(".pg-editor:not([hidden])");
const picker = (page) => page.locator('.pg-bar input[type="file"]').first();
const ribbon = (page, name) => editor(page).getByRole("button", { name, exact: true }).or(editor(page).getByRole("tab", { name, exact: true })).first();
const textVisible = (page, text) => page.waitForFunction((expected) => document.querySelector(".pg-editor:not([hidden])")?.innerText.includes(expected), text, { timeout: 60000 });

async function download(page, action, filename) {
  const [file] = await Promise.all([page.waitForEvent("download", { timeout: 30000 }), action()]);
  const path = join(output, filename || file.suggestedFilename());
  await file.saveAs(path);
  return path;
}
function officePart(path, part) {
  const parts = unzipSync(readFileSync(path));
  assert.ok(parts["[Content_Types].xml"], "Office package content types missing");
  assert.ok(parts[part], "Office part missing: " + part);
  return strFromU8(parts[part]);
}
async function saveAndReopen(page, filename, expected, part) {
  await page.locator("body").press("Escape");
  const saved = await download(page, () => page.locator(".pg-bar").getByRole("button", { name: "Save", exact: true }).click(), filename);
  const xml = officePart(saved, part);
  await picker(page).setInputFiles(saved);
  await textVisible(page, expected);
  return xml;
}

await exercise("Word editing, heading, table, list and italic ribbon", async (page) => {
  await picker(page).setInputFiles(join(fixtures, "WordFixture.docx"));
  await textVisible(page, "Office Word Fixture");
  const surface = editor(page).locator(".ProseMirror").first();
  await surface.locator("h1").first().click();
  await page.keyboard.press("Home");
  await page.keyboard.press("Shift+End");
  await ribbon(page, "Italic").click();
  await surface.locator("h1").first().press("End");
  await page.keyboard.press("Enter");
  await ribbon(page, "Insert").click();
  await ribbon(page, "Insert table").click();
  await page.getByRole("gridcell", { name: "2 × 2", exact: true }).click();
  await surface.locator("table").nth(1).waitFor();
  assert.ok(await ribbon(page, "Page numbers").isEnabled());
  await ribbon(page, "Home").click();
  await ribbon(page, "Export").click();
  const ribbonFile = await download(page, () => page.getByRole("menuitem", { name: /^Word document \(\.docx\)/ }).first().click(), "ribbon.docx");
  assert.match(officePart(ribbonFile, "word/document.xml"), /Office Word Fixture/);
  const xml = await saveAndReopen(page, "verified.docx", "Office Word Fixture", "word/document.xml");
  assert.match(xml, /<w:i\/>/);
  assert.match(xml, /<w:pStyle w:val="Heading1"/);
  assert.match(xml, /<w:tbl>/);
  assert.match(xml, /<w:numPr>/);
  assert.match(xml, /bold phrase/);
});

await exercise("Excel formulas, bold ribbon, merges and multiple sheets", async (page) => {
  await picker(page).setInputFiles(join(fixtures, "ExcelFixture.xlsx"));
  await textVisible(page, "42");
  const cell = editor(page).locator('[role="gridcell"], .spreadsheet-grid, canvas').first();
  const box = await cell.boundingBox();
  assert.ok(box);
  await page.mouse.click(box.x + 40, box.y + 10);
  await ribbon(page, "Bold").click();
  await page.keyboard.type("8");
  await page.keyboard.press("Enter");
  await textVisible(page, "56");
  await ribbon(page, "Second").click();
  await textVisible(page, "Second sheet");
  await ribbon(page, "Numbers").click();
  await ribbon(page, "Add sheet").click();
  await ribbon(page, "Export").click();
  const ribbonFile = await download(page, () => page.getByRole("menuitem", { name: "XLSX", exact: true }).click(), "ribbon.xlsx");
  assert.match(officePart(ribbonFile, "xl/worksheets/sheet1.xml"), /<f>A1\*A2<\/f>/);
  const xml = await saveAndReopen(page, "verified.xlsx", "56", "xl/worksheets/sheet1.xml");
  assert.match(xml, /<f>A1\*A2<\/f>/);
  assert.match(xml, /<v>8<\/v>/);
  assert.match(xml, /<mergeCell ref="B2:C2"/);
  const workbook = officePart(join(output, "verified.xlsx"), "xl/workbook.xml");
  assert.match(workbook, /name="Second"/);
  assert.equal((workbook.match(/<sheet /g) || []).length, 3);
  assert.match(officePart(join(output, "verified.xlsx"), "xl/styles.xml"), /<b\/>/);
});

await exercise("PowerPoint text, shape alignment, speaker notes and themes", async (page) => {
  await page.emulateMedia({ colorScheme: "dark" });
  await picker(page).setInputFiles(join(fixtures, "PowerPointFixture.pptx"));
  await textVisible(page, "Editable PowerPoint");
  await textVisible(page, "Shape text");
  const appearance = () => editor(page).evaluate((panel) => {
    const style = (selector, pseudo) => getComputedStyle(panel.querySelector(selector), pseudo);
    const luminance = (rgb) => {
      const channels = rgb.match(/\d+/g).slice(0, 3).map((n) => {
        const srgb = Number(n) / 255;
        return srgb <= 0.04045 ? srgb / 12.92 : ((srgb + 0.055) / 1.055) ** 2.4;
      });
      return channels[0] * 0.2126 + channels[1] * 0.7152 + channels[2] * 0.0722;
    };
    const notes = luminance(style('[data-testid="presentation-notes-editor"]').backgroundColor);
    const placeholder = luminance(style('[data-testid="presentation-slide-notes"]', "::placeholder").color);
    const slide = style('[data-testid="presentation-slide-canvas"]');
    return {
      surfaces: [
        luminance(style('[data-testid="presentation-stage"]').backgroundColor),
        luminance(style(".presentation-window__rail").backgroundColor),
        notes,
        luminance(style('[data-testid="presentation-status-bar"]').backgroundColor),
      ],
      notesContrast: (Math.max(notes, placeholder) + 0.05) / (Math.min(notes, placeholder) + 0.05),
      slide: [slide.backgroundColor, slide.color],
    };
  });
  const light = await appearance();
  assert.ok(light.surfaces.every((value) => value > 0.75), "Light mode should keep the presentation workspace light");
  assert.ok(light.notesContrast >= 4.5, "Notes placeholder needs readable contrast");
  await page.getByRole("button", { name: "Use dark theme" }).click();
  await page.locator('html[data-theme-mode="dark"]').waitFor();
  const dark = await appearance();
  assert.ok(dark.surfaces.every((value) => value < 0.2), "Dark mode should darken the workspace");
  assert.ok(dark.notesContrast >= 4.5, "Dark notes placeholder needs readable contrast");
  assert.deepEqual(dark.slide, light.slide, "Changing the app theme should preserve slide colors");
  await page.getByRole("button", { name: "Use light theme" }).click();
  await page.locator("html:not([data-theme-mode])").waitFor();
  assert.deepEqual(await appearance(), light, "Switching back should restore the light workspace");
  await ribbon(page, "Slide 2").click();
  await textVisible(page, "Second slide");
  const notes = editor(page).getByTestId("presentation-slide-notes");
  assert.equal(await notes.inputValue(), "Imported fixture note.\nSecond notes line.");
  await ribbon(page, "New Slide").click();
  await ribbon(page, "Slide 3").waitFor();
  await ribbon(page, "Slide 1").click();
  await textVisible(page, "Editable PowerPoint");
  const writtenNotes = "Windows QA & review.\nKeep this speaker note.";
  await notes.fill(writtenNotes);
  await ribbon(page, "Export").click();
  const ribbonFile = await download(page, () => page.getByRole("menuitem", { name: "PPTX", exact: true }).click(), "ribbon.pptx");
  assert.match(officePart(ribbonFile, "ppt/slides/slide1.xml"), /Shape text/);
  assert.match(officePart(ribbonFile, "ppt/notesSlides/notesSlide1.xml"), /Windows QA &amp; review\./);
  const xml = await saveAndReopen(page, "verified.pptx", "Editable PowerPoint", "ppt/slides/slide1.xml");
  assert.match(xml, /Editable PowerPoint/);
  assert.match(xml, /Shape text/);
  assert.match(xml, /<a:bodyPr wrap="square" anchor="ctr"\/><a:lstStyle\/><a:p><a:pPr algn="ctr"[^]*?<a:t>Shape text<\/a:t>/);
  const saved = join(output, "verified.pptx");
  assert.match(officePart(saved, "ppt/slides/slide2.xml"), /Second slide/);
  assert.ok(officePart(saved, "ppt/slides/slide3.xml"));
  assert.match(officePart(saved, "ppt/notesSlides/notesSlide2.xml"), /Imported fixture note\./);
  assert.equal(await notes.inputValue(), writtenNotes);
  await ribbon(page, "Slide 2").click();
  assert.equal(await notes.inputValue(), "Imported fixture note.\nSecond notes line.");
});

await exercise("Create Office-format files from the workspace", async (page) => {
  for (const [label, extension, part] of [
    ["Word (.docx)", "docx", "word/document.xml"],
    ["Excel (.xlsx)", "xlsx", "xl/workbook.xml"],
    ["PowerPoint (.pptx)", "pptx", "ppt/presentation.xml"],
  ]) {
    await page.locator(".pg-bar").getByRole("button", { name: "New", exact: true }).click();
    await page.getByRole("dialog", { name: "Create a new file" }).getByRole("button", { name: label, exact: true }).click();
    await page.waitForFunction(() => document.querySelector(".pg-editor:not([hidden])") && !document.querySelector(".pg-editor:not([hidden]) .pg-loading"));
    await page.waitForTimeout(1200);
    const saved = await download(page, () => page.locator(".pg-bar").getByRole("button", { name: "Save", exact: true }).click(), "created." + extension);
    assert.ok(officePart(saved, part));
  }
});

await exercise("Desktop Office Save suggests a separate copy", async (page) => {
  await page.addInitScript((bytes) => {
    let files = [{ handle: "original", name: "OfficeOriginal.docx", bytes: new Uint8Array(bytes) }];
    window.mrofficeEditorsDesktop = {
      platform: "win32",
      takeOpenFiles: async () => {
        const opened = files;
        files = [];
        return { files: opened, refused: [], commands: [] };
      },
      onFilesWaiting: () => () => {},
      onCommand: () => () => {},
      setEdited: () => {},
      saveFile: async ({ handle, name, saveAs, preferSuggestedName }) => {
        window.officeSaveRequest = { handle, name, saveAs, preferSuggestedName };
        return { handle: "copy", name, written: true };
      },
    };
  }, Array.from(readFileSync(join(fixtures, "WordFixture.docx"))));
  await page.reload();
  await textVisible(page, "Office Word Fixture");
  const save = page.locator(".pg-bar").getByRole("button", { name: "Save", exact: true });
  await save.click();
  await page.getByRole("tab", { name: "OfficeOriginal - edited.docx", exact: true }).waitFor();
  assert.deepEqual(await page.evaluate(() => window.officeSaveRequest), {
    handle: "original", name: "OfficeOriginal - edited.docx", saveAs: true, preferSuggestedName: true,
  });
  await save.click();
  await page.waitForFunction(() => window.officeSaveRequest?.handle === "copy");
  assert.equal(await page.evaluate(() => window.officeSaveRequest.saveAs), false);
});

await exercise("Code editor undo, redo and formatting ribbon", async (page) => {
  await picker(page).setInputFiles({ name: "ribbon.js", mimeType: "text/javascript", buffer: Buffer.from("const sample={a:1,b:2};") });
  const surface = editor(page).locator(".cm-content");
  await surface.click({ timeout: 60000 });
  await page.keyboard.press("Control+End");
  await page.keyboard.insertText("\nconsole.log(sample)");
  await textVisible(page, "console.log(sample)");
  await ribbon(page, "Undo").click();
  await page.waitForFunction(() => !document.querySelector(".pg-editor:not([hidden]) .cm-content")?.textContent.includes("console.log"));
  await ribbon(page, "Redo").click();
  await textVisible(page, "console.log(sample)");
  await ribbon(page, "Format document (Shift+Alt+F)").click();
  await textVisible(page, "const sample = { a: 1, b: 2 };");
  const path = await download(page, () => page.locator(".pg-bar").getByRole("button", { name: "Save", exact: true }).click(), "verified.js");
  assert.match(readFileSync(path, "utf8"), /console\.log\(sample\);/);
});

await exercise("PDF fit, zoom and page rotation ribbon", async (page) => {
  const source = await context.newPage();
  await source.setContent("<h1>PDF ribbon fixture</h1><p>Second line</p>");
  const file = join(output, "ribbon-fixture.pdf");
  await source.pdf({ path: file });
  await source.close();
  await picker(page).setInputFiles(file);
  const fit = ribbon(page, "Fit width");
  await fit.click({ timeout: 60000 });
  await ribbon(page, "Fit page").click();
  await ribbon(page, "Rotate page right 90°").click();
  await ribbon(page, "Rotate page left 90°").click();
  await editor(page).locator("canvas").first().waitFor();
});

await browser.close();
if (errors.length || failures.length) {
  console.error([...failures, ...errors].join("\n"));
  process.exitCode = 1;
}
console.log("Artifacts:", output);
