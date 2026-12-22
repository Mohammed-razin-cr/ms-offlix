/*! MR Office - https://mroffice.ai | SPDX-License-Identifier: AGPL-3.0-only */
import { OfficePackage, S, REL, attr, child, children, elements, value, relationshipId, xmlEscape as esc, packOffice, relationships, type Parts } from "@mrnote/core/office/package";
import type { SpreadsheetCell as Cell } from "@mrnote/core/web/lib/spreadsheet/cell-buttons";
import { matchingChartValueCache } from "@mrnote/core/web/lib/spreadsheet/chart-value-cache";

type Merge = { row: number; col: number; rowSpan: number; colSpan: number };
export type OfficeSheet = { id: string; name: string; rowCount: number; columnCount: number; cells: Record<string, Cell>; merges?: Merge[] };
export type OfficeWorkbook = { type: string; title: string; sheets: OfficeSheet[] } & Record<string, unknown>;
type Style = NonNullable<Cell["style"]>;
const BASE = "application/vnd.openxmlformats-officedocument.spreadsheetml.";

function coordinates(address: string): [number, number] | undefined {
  const match = /^\$?([A-Z]{1,3})\$?([1-9]\d{0,6})$/i.exec(address);
  if (!match) return;
  const col = [...match[1].toUpperCase()].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0) - 1;
  const row = Number(match[2]) - 1;
  if (row < 1048576 && col < 16384) return [row, col];
}
function address(row: number, col: number): string {
  let letters = "";
  for (let n = col + 1; n > 0; n = Math.floor((n - 1) / 26)) letters = String.fromCharCode(65 + (n - 1) % 26) + letters;
  return letters + (row + 1);
}
function color(node: Element | undefined): string | undefined {
  const rgb = attr(node, "rgb");
  return /^[a-f0-9]{6,8}$/i.test(rgb) ? "#" + rgb.slice(-6) : undefined;
}
function readStyles(root: Element | undefined): Style[] {
  const fonts = children(child(root, "fonts"), "font");
  const fills = children(child(root, "fills"), "fill");
  const formats = new Map(children(child(root, "numFmts"), "numFmt").map((n) => [attr(n, "numFmtId"), attr(n, "formatCode")]));
  return children(child(root, "cellXfs"), "xf").map((xf) => {
    const font = fonts[Number(attr(xf, "fontId"))];
    const fill = child(fills[Number(attr(xf, "fillId"))], "patternFill");
    const style: Style = {};
    for (const [tag, key] of [["b", "bold"], ["i", "italic"], ["u", "underline"], ["strike", "strikethrough"]] as const) {
      const el = child(font, tag);
      if (el && !["0", "false", "none"].includes(attr(el, "val"))) style[key] = true;
    }
    const fontColor = color(child(font, "color"));
    const fillColor = attr(fill, "patternType") === "solid" && color(child(fill, "fgColor"));
    if (fontColor) style.color = fontColor;
    if (fillColor) style.backgroundColor = fillColor;
    const name = attr(child(font, "name"), "val");
    const size = Number(attr(child(font, "sz"), "val"));
    if (name) style.fontFamily = name;
    if (size > 0) style.fontSize = size * 4 / 3;
    const numberFormat = formats.get(attr(xf, "numFmtId")) ?? ({ "1": "0", "2": "0.00", "3": "#,##0", "4": "#,##0.00", "9": "0%", "10": "0.00%", "14": "m/d/yy", "22": "m/d/yy h:mm" })[attr(xf, "numFmtId")];
    if (numberFormat) style.numberFormat = numberFormat;
    return style;
  });
}

export function importXlsx(title: string, bytes: Uint8Array): OfficeWorkbook {
  const archive = new OfficePackage(bytes);
  const main = archive.main();
  const relations = archive.relations(main);
  const sharedPath = relations.find((r) => r.type === "sharedStrings")?.path;
  const strings = sharedPath ? elements(archive.read(sharedPath), "si").map((si) => elements(si, "t").map(value).join("")) : [];
  const stylePath = relations.find((r) => r.type === "styles")?.path;
  const styles = readStyles(stylePath ? archive.read(stylePath) : undefined);
  const sheets: OfficeSheet[] = [];
  for (const sheet of elements(archive.read(main), "sheet")) {
    const path = relations.find((r) => r.id === relationshipId(sheet) && r.type === "worksheet")?.path;
    if (!path) continue;
    const root = archive.read(path);
    if (!root) throw new Error("Missing worksheet: " + attr(sheet, "name"));
    const cells: Record<string, Cell> = {};
    let rowCount = 100, columnCount = 26;
    for (const cell of elements(child(root, "sheetData"), "c")) {
      const position = coordinates(attr(cell, "r"));
      if (!position) continue;
      const [r, c] = position;
      const t = attr(cell, "t");
      const raw = value(child(cell, "v"));
      const formula = value(child(cell, "f"));
      const text = t === "s" ? strings[Number(raw)] ?? "" : t === "inlineStr" ? elements(child(cell, "is"), "t").map(value).join("") : t === "b" ? raw === "1" ? "TRUE" : "FALSE" : raw;
      const numeric = (!t || t === "n") && text.trim() !== "" && Number.isFinite(Number(text));
      const style = styles[Number(attr(cell, "s"))];
      const result: Cell = { value: formula ? "=" + formula : text, kind: numeric ? "number" : "text" };
      if (formula) { result.formula = "=" + formula; if (raw !== "") result.display = text; }
      else if (["s", "inlineStr", "str"].includes(t)) result.stringValue = true;
      if (style && Object.keys(style).length) result.style = style;
      if (text || formula || result.style) cells[`${r}:${c}`] = result;
      rowCount = Math.max(rowCount, r + 1);
      columnCount = Math.max(columnCount, c + 1);
    }
    const merges = elements(root, "mergeCell").flatMap((merge) => {
      const [start, end] = attr(merge, "ref").split(":").map(coordinates);
      if (!start || !end || end[0] < start[0] || end[1] < start[1]) return [];
      rowCount = Math.max(rowCount, end[0] + 1); columnCount = Math.max(columnCount, end[1] + 1);
      return [{ row: start[0], col: start[1], rowSpan: end[0] - start[0] + 1, colSpan: end[1] - start[1] + 1 }];
    });
    sheets.push({ id: "sheet-" + (sheets.length + 1), name: attr(sheet, "name") || "Sheet" + (sheets.length + 1), rowCount, columnCount, cells, ...(merges.length ? { merges } : {}) });
  }
  if (!sheets.length) throw new Error("Workbook contains no editable worksheets.");
  return { type: "mrnote.spreadsheet.v1", title, sheets };
}

export function exportXlsx(book: OfficeWorkbook): Uint8Array {
  const parts: Parts = {}, types: Record<string, string> = {};
  const styleList: Style[] = [{}], styleIndexes = new Map<string, number>();
  const styleId = (style: Style | undefined) => {
    if (!style || !Object.keys(style).length) return 0;
    const key = JSON.stringify(style);
    if (!styleIndexes.has(key)) { styleIndexes.set(key, styleList.length); styleList.push(style); }
    return styleIndexes.get(key)!;
  };
  const names = new Set<string>();
  const sheets = book.sheets.map((sheet, i) => {
    const invalid = /[\\\/?*\[\]:]/g;
    const baseName = (sheet.name.replace(invalid, "_").replace(/^'+|'+$/g, "") || "Sheet").slice(0, 31);
    let name = baseName, suffix = 2;
    while (names.has(name.toLowerCase())) { const end = " " + suffix++; name = baseName.slice(0, 31 - end.length) + end; }
    names.add(name.toLowerCase());
    const grouped = new Map<number, Array<[number, Cell]>>();
    for (const [key, cell] of Object.entries(sheet.cells ?? {})) {
      const [row, col] = key.split(":").map(Number);
      if (!Number.isInteger(row) || !Number.isInteger(col) || row < 0 || col < 0 || row >= 1048576 || col >= 16384) continue;
      if (!grouped.has(row)) grouped.set(row, []);
      grouped.get(row)!.push([col, cell]);
    }
    const data = [...grouped].sort(([a], [b]) => a - b).map(([row, entries]) => `<row r="${row + 1}">${entries.sort(([a], [b]) => a - b).map(([col, cell]) => {
      const start = `<c r="${address(row, col)}" s="${styleId(cell.style)}"`;
      const text = String(cell.value ?? "");
      if (cell.formula) {
        const cached = matchingChartValueCache(cell.chartValueCache, text) ? cell.chartValueCache.value : undefined;
        return start + `><f>${esc(cell.formula.replace(/^=/, ""))}</f>${cached === undefined ? "" : `<v>${cached}</v>`}</c>`;
      }
      if (cell.kind === "number" && text.trim() !== "" && Number.isFinite(Number(text))) return start + `><v>${Number(text)}</v></c>`;
      if (!cell.stringValue && /^(TRUE|FALSE)$/i.test(text)) return start + ` t="b"><v>${text.toUpperCase() === "TRUE" ? 1 : 0}</v></c>`;
      return start + ` t="inlineStr"><is><t xml:space="preserve">${esc(text)}</t></is></c>`;
    }).join("")}</row>`).join("");
    const merges = (sheet.merges ?? []).filter((m) => m.rowSpan > 1 || m.colSpan > 1);
    const path = `xl/worksheets/sheet${i + 1}.xml`;
    parts[path] = `<worksheet xmlns="${S}"><sheetData>${data}</sheetData>${merges.length ? `<mergeCells count="${merges.length}">${merges.map((m) => `<mergeCell ref="${address(m.row, m.col)}:${address(m.row + m.rowSpan - 1, m.col + m.colSpan - 1)}"/>`).join("")}</mergeCells>` : ""}</worksheet>`;
    types[path] = BASE + "worksheet+xml";
    return `<sheet name="${esc(name)}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`;
  });
  const rgb = (color: unknown) => /^#[0-9a-f]{6}$/i.test(String(color)) ? "FF" + String(color).slice(1) : undefined;
  const fonts = styleList.map((style) => `<font>${style.bold ? "<b/>" : ""}${style.italic ? "<i/>" : ""}${style.underline ? "<u/>" : ""}${style.strikethrough ? "<strike/>" : ""}<sz val="${style.fontSize ? style.fontSize * 3 / 4 : 11}"/>${rgb(style.color) ? `<color rgb="${rgb(style.color)}"/>` : ""}<name val="${esc(style.fontFamily || "Calibri")}"/></font>`).join("");
  const fills = '<fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' + styleList.map((s) => rgb(s.backgroundColor) ? `<fill><patternFill patternType="solid"><fgColor rgb="${rgb(s.backgroundColor)}"/><bgColor indexed="64"/></patternFill></fill>` : '<fill><patternFill patternType="none"/></fill>').join("");
  const formats = styleList.flatMap((s, i) => s.numberFormat ? [`<numFmt numFmtId="${164 + i}" formatCode="${esc(s.numberFormat)}"/>`] : []);
  const xfs = styleList.map((s, i) => `<xf numFmtId="${s.numberFormat ? 164 + i : 0}" fontId="${i}" fillId="${i + 2}" borderId="0" xfId="0" applyFont="1" applyFill="1"${s.numberFormat ? ' applyNumberFormat="1"' : ""}/>`).join("");
  parts["xl/styles.xml"] = `<styleSheet xmlns="${S}">${formats.length ? `<numFmts count="${formats.length}">${formats.join("")}</numFmts>` : ""}<fonts count="${styleList.length}">${fonts}</fonts><fills count="${styleList.length + 2}">${fills}</fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="${styleList.length}">${xfs}</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`;
  parts["xl/workbook.xml"] = `<workbook xmlns="${S}" xmlns:r="${REL}"><sheets>${sheets.join("")}</sheets><calcPr calcId="0" fullCalcOnLoad="1"/></workbook>`;
  parts["xl/_rels/workbook.xml.rels"] = relationships([...sheets.map((_, i) => ({ id: `rId${i + 1}`, type: "worksheet", target: `worksheets/sheet${i + 1}.xml` })), { id: `rId${sheets.length + 1}`, type: "styles", target: "styles.xml" }]);
  types["xl/workbook.xml"] = BASE + "sheet.main+xml"; types["xl/styles.xml"] = BASE + "styles+xml";
  return packOffice(parts, "xl/workbook.xml", types);
}
