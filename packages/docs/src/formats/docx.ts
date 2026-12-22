/*! MR Office - https://mroffice.ai | SPDX-License-Identifier: AGPL-3.0-only */
import { OfficePackage, W, attr, child, children, elements, value, xmlEscape as esc, packOffice, relationships } from "@mrnote/core/office/package";

type Mark = { type: string; attrs?: Record<string, unknown> };
type Node = { type: string; text?: string; attrs?: Record<string, unknown>; marks?: Mark[]; content?: Node[] };
const enabled = (node: Element | undefined) => !!node && !["0", "false", "off", "none"].includes(attr(node, "val"));
const paragraph = (): Node => ({ type: "paragraph" });

function readRun(run: Element): Node[] {
  const props = child(run, "rPr");
  const marks: Mark[] = [];
  for (const [word, type] of [["b", "bold"], ["i", "italic"], ["u", "underline"], ["strike", "strike"]]) {
    if (enabled(child(props, word))) marks.push({ type });
  }
  const color = attr(child(props, "color"), "val");
  const size = Number(attr(child(props, "sz"), "val")) / 2;
  const style: Record<string, string> = {};
  if (/^[0-9a-f]{6}$/i.test(color)) style.color = "#" + color;
  if (size > 0 && size <= 400) style.fontSize = size + "pt";
  const font = attr(child(props, "rFonts"), "ascii");
  if (font) style.fontFamily = font;
  if (Object.keys(style).length) marks.push({ type: "textStyle", attrs: style });
  const result: Node[] = [];
  for (const part of Array.from(run.children)) {
    if (part.localName === "br" || part.localName === "cr") result.push({ type: "hardBreak" });
    else if (part.localName === "t" || part.localName === "tab") {
      const text = part.localName === "tab" ? "\t" : value(part);
      if (text) result.push({ type: "text", text, ...(marks.length ? { marks } : {}) });
    }
  }
  return result;
}

function readParagraph(p: Element): Node {
  const props = child(p, "pPr");
  const heading = /^heading\s*([1-6])$/i.exec(attr(child(props, "pStyle"), "val"));
  const attrs: Record<string, unknown> = heading ? { level: Number(heading[1]) } : {};
  const alignment = attr(child(props, "jc"), "val");
  if (["left", "right", "center", "both"].includes(alignment)) attrs.textAlign = alignment === "both" ? "justify" : alignment;
  const content = elements(p, "r").flatMap(readRun);
  return { type: heading ? "heading" : "paragraph", ...(Object.keys(attrs).length ? { attrs } : {}), ...(content.length ? { content } : {}) };
}

function readBlocks(parent: Element, listKinds: Map<string, string>): Node[] {
  const result: Node[] = [];
  for (const item of Array.from(parent.children)) {
    if (item.localName === "p") {
      const p = readParagraph(item);
      const id = attr(child(child(child(item, "pPr"), "numPr"), "numId"), "val");
      const style = attr(child(child(item, "pPr"), "pStyle"), "val");
      const kind = listKinds.get(id) ?? (/^ListBullet/i.test(style) ? "bulletList" : /^ListNumber/i.test(style) ? "orderedList" : undefined);
      if (kind) {
        const last = result.at(-1);
        const listItem: Node = { type: "listItem", content: [p] };
        if (last?.type === kind) last.content!.push(listItem);
        else result.push({ type: kind, content: [listItem] });
      } else result.push(p);
    } else if (item.localName === "tbl") {
      const rows = children(item, "tr").map((r) => ({
        type: "tableRow", content: children(r, "tc").map((c) => {
          const content = readBlocks(c, listKinds);
          const colspan = Math.max(1, Number(attr(child(child(c, "tcPr"), "gridSpan"), "val")) || 1);
          return { type: "tableCell", attrs: { colspan, rowspan: 1 }, content: content.length ? content : [paragraph()] };
        }),
      })).filter((r) => r.content.length);
      if (rows.length) result.push({ type: "table", content: rows });
    }
  }
  return result;
}

export function importDocx(bytes: Uint8Array): Record<string, unknown> {
  const archive = new OfficePackage(bytes);
  const main = archive.main();
  const body = child(archive.read(main), "body");
  if (!body) throw new Error("Word document has no body.");
  const numberingPath = archive.relations(main).find((r) => r.type === "numbering")?.path;
  const numbering = numberingPath ? archive.read(numberingPath) : undefined;
  const kinds = new Map(children(numbering, "abstractNum").map((n) => [attr(n, "abstractNumId"), attr(elements(n, "numFmt")[0], "val") === "bullet" ? "bulletList" : "orderedList"]));
  const listKinds = new Map(children(numbering, "num").map((n) => [attr(n, "numId"), kinds.get(attr(child(n, "abstractNumId"), "val")) ?? "orderedList"]));
  const content = readBlocks(body, listKinds);
  return { type: "doc", content: content.length ? content : [paragraph()] };
}

function run(node: Node): string {
  if (node.type === "hardBreak") return "<w:r><w:br/></w:r>";
  if (node.type !== "text") return (node.content ?? []).map(run).join("");
  const marks = node.marks ?? [];
  const style = marks.find((m) => m.type === "textStyle")?.attrs ?? {};
  const props = marks.map((mark) => ({ bold: "<w:b/>", italic: "<w:i/>", underline: '<w:u w:val="single"/>', strike: "<w:strike/>" })[mark.type] ?? "").join("");
  const size = parseFloat(String(style.fontSize ?? ""));
  const color = /^#[0-9a-f]{6}$/i.test(String(style.color)) ? String(style.color).slice(1) : "";
  const format = props + (style.fontFamily ? `<w:rFonts w:ascii="${esc(style.fontFamily)}" w:hAnsi="${esc(style.fontFamily)}"/>` : "") + (color ? `<w:color w:val="${color}"/>` : "") + (Number.isFinite(size) && size > 0 ? `<w:sz w:val="${Math.round(size * 2)}"/>` : "");
  return `<w:r>${format ? "<w:rPr>" + format + "</w:rPr>" : ""}${String(node.text ?? "").split(/(\t|\n)/).map((t) => t === "\t" ? "<w:tab/>" : t === "\n" ? "<w:br/>" : `<w:t xml:space="preserve">${esc(t)}</w:t>`).join("")}</w:r>`;
}

function block(node: Node, numbering?: number): string {
  const content = node.content ?? [];
  if (node.type === "paragraph" || node.type === "heading") {
    const alignment = String(node.attrs?.textAlign ?? "");
    const level = Math.min(6, Math.max(1, Number(node.attrs?.level) || 1));
    const props = (node.type === "heading" ? `<w:pStyle w:val="Heading${level}"/>` : "") + (numbering ? `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="${numbering}"/></w:numPr>` : "") + (["left","right","center","justify"].includes(alignment) ? `<w:jc w:val="${alignment === "justify" ? "both" : alignment}"/>` : "");
    return `<w:p>${props ? "<w:pPr>" + props + "</w:pPr>" : ""}${content.map(run).join("")}</w:p>`;
  }
  if (node.type === "orderedList" || node.type === "bulletList") return content.map((item) => (item.content ?? []).map((p, i) => block(p, i === 0 ? node.type === "orderedList" ? 2 : 1 : undefined)).join("")).join("");
  if (node.type === "table") {
    const cols = Math.max(1, ...content.map((r) => (r.content ?? []).reduce((n, c) => n + (Number(c.attrs?.colspan) || 1), 0)));
    return `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>${["top","left","bottom","right","insideH","insideV"].map((edge) => `<w:${edge} w:val="single" w:sz="4" w:color="auto"/>`).join("")}</w:tblBorders></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1440"/>'.repeat(cols)}</w:tblGrid>${content.map((row) => `<w:tr>${(row.content ?? []).map((cell) => `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/>${Number(cell.attrs?.colspan) > 1 ? `<w:gridSpan w:val="${Number(cell.attrs?.colspan)}"/>` : ""}</w:tcPr>${(cell.content ?? []).map((n) => block(n)).join("") || "<w:p/>"}</w:tc>`).join("")}</w:tr>`).join("")}</w:tbl>`;
  }
  return content.map((n) => block(n, numbering)).join("");
}

export function exportDocx(content: Record<string, unknown>): Uint8Array {
  const styles = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' + Array.from({ length: 6 }, (_, i) => `<w:style w:type="paragraph" w:styleId="Heading${i + 1}"><w:name w:val="heading ${i + 1}"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="${i}"/></w:pPr><w:rPr><w:b/><w:sz w:val="${Math.max(24, 40 - i * 4)}"/></w:rPr></w:style>`).join("");
  const numbering = [1, 2].map((id) => `<w:abstractNum w:abstractNumId="${id}"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="${id === 1 ? "bullet" : "decimal"}"/><w:lvlText w:val="${id === 1 ? "•" : "%1."}"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>`).join("") + [1, 2].map((id) => `<w:num w:numId="${id}"><w:abstractNumId w:val="${id}"/></w:num>`).join("");
  const base = "application/vnd.openxmlformats-officedocument.wordprocessingml.";
  return packOffice({
    "word/document.xml": `<w:document xmlns:w="${W}"><w:body>${block(content as Node) || "<w:p/>"}<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>`,
    "word/styles.xml": `<w:styles xmlns:w="${W}">${styles}</w:styles>`,
    "word/numbering.xml": `<w:numbering xmlns:w="${W}">${numbering}</w:numbering>`,
    "word/_rels/document.xml.rels": relationships([{ id: "rId1", type: "styles", target: "styles.xml" }, { id: "rId2", type: "numbering", target: "numbering.xml" }]),
  }, "word/document.xml", { "word/document.xml": base + "document.main+xml", "word/styles.xml": base + "styles+xml", "word/numbering.xml": base + "numbering+xml" });
}
