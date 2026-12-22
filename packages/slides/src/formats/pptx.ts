/*! MR Office - https://mroffice.ai | SPDX-License-Identifier: AGPL-3.0-only */
import { OfficePackage, A, P, REL, attr, child, children, elements, value, relationshipId, xmlEscape as esc, packOffice, relationships, type Parts } from "@mrnote/core/office/package";

type TextStyle = { fontSize?: number; bold?: boolean; italic?: boolean; underline?: boolean; color?: string; fontFamily?: string; align?: string; verticalAlign?: string };
type Block = { id: string; type: string; text?: string; shape?: string; left?: number; top?: number; width?: number; height?: number; rotation?: number; fill?: string; stroke?: string; outlineColor?: string; style?: TextStyle; paragraphs?: Array<{ text: string; bullet?: string; level?: number }> };
type Slide = { id: string; title?: string; layout?: string; blocks: Block[]; backgroundColor?: string; widthEmu?: number; heightEmu?: number; notes?: string };
type Deck = { type: string; title: string; slides: unknown[] } & Record<string, unknown>;
const WIDTH = 9_144_000, HEIGHT = 5_143_500;
const BASE = "application/vnd.openxmlformats-officedocument.presentationml.";
const namespaces = `xmlns:p="${P}" xmlns:a="${A}" xmlns:r="${REL}"`;
const shapeKinds: Record<string, string> = { rect: "rectangle", roundRect: "rounded-rectangle", ellipse: "ellipse", triangle: "triangle", diamond: "diamond", line: "line", rightArrow: "arrow" };
const solid = (node: Element | undefined) => {
  const color = attr(child(child(node, "solidFill"), "srgbClr"), "val");
  return /^[0-9a-f]{6}$/i.test(color) ? "#" + color : undefined;
};
const positive = (value: unknown, fallback: number) => Number(value) > 0 && Number.isFinite(Number(value)) ? Math.round(Number(value)) : fallback;

function paragraphText(paragraph: Element): string {
  return Array.from(paragraph.children).map((item) => item.localName === "br" ? "\n" : value(child(item, "t"))).join("");
}

function readNotes(archive: OfficePackage, slidePath: string): string {
  const path = archive.relations(slidePath).find((relation) => relation.type === "notesSlide")?.path;
  if (!path) return "";
  const shapes = children(child(child(archive.read(path), "cSld"), "spTree"), "sp");
  return shapes
    .filter((shape) => attr(child(child(child(shape, "nvSpPr"), "nvPr"), "ph"), "type") === "body")
    .flatMap((shape) => children(child(shape, "txBody"), "p").map(paragraphText))
    .join("\n");
}

export function importPptx(title: string, bytes: Uint8Array): Deck {
  const archive = new OfficePackage(bytes), main = archive.main(), root = archive.read(main);
  const refs = archive.relations(main), size = child(root, "sldSz");
  const width = positive(attr(size, "cx"), WIDTH), height = positive(attr(size, "cy"), HEIGHT);
  const slides: Slide[] = [];
  for (const slideId of children(child(root, "sldIdLst"), "sldId")) {
    const path = refs.find((r) => r.id === relationshipId(slideId) && r.type === "slide")?.path;
    if (!path) continue;
    const slide = archive.read(path);
    const cs = child(slide, "cSld");
    const blocks: Block[] = [];
    for (const shape of elements(child(cs, "spTree"), "sp")) {
      const props = child(shape, "spPr");
      const transform = child(props, "xfrm");
      const off = child(transform, "off"), ext = child(transform, "ext");
      const body = child(shape, "txBody");
      const paragraphs = children(body, "p").map((p) => ({ text: paragraphText(p), bullet: child(child(p, "pPr"), "buChar") ? "bullet" : child(child(p, "pPr"), "buAutoNum") ? "number" : "none", level: Number(attr(child(p, "pPr"), "lvl")) || 0 }));
      const text = paragraphs.map((p) => p.text).join("\n");
      const ph = elements(child(shape, "nvSpPr"), "ph")[0];
      const titlePlaceholder = ["title", "ctrTitle"].includes(attr(ph, "type"));
      if (!text && ph) continue;
      const run = elements(body, "rPr")[0];
      const style: TextStyle = {};
      const points = Number(attr(run, "sz")) / 100;
      if (points > 0) style.fontSize = points * 4 / 3;
      else if (titlePlaceholder) style.fontSize = 40;
      if (attr(run, "b") === "1") style.bold = true;
      if (attr(run, "i") === "1") style.italic = true;
      if (attr(run, "u") && attr(run, "u") !== "none") style.underline = true;
      const color = solid(run);
      if (color) style.color = color;
      const align = attr(elements(body, "pPr")[0], "algn");
      if (align) style.align = ({ l: "left", ctr: "center", r: "right", just: "justify" } as Record<string, string>)[align];
      const anchor = attr(child(body, "bodyPr"), "anchor");
      if (anchor) style.verticalAlign = ({ t: "top", ctr: "middle", b: "bottom" } as Record<string, string>)[anchor];
      const preset = attr(child(props, "prstGeom"), "prst");
      const textbox = !!ph || attr(child(child(shape, "nvSpPr"), "cNvSpPr"), "txBox") === "1" || !preset;
      const fill = solid(props), stroke = solid(child(props, "ln"));
      blocks.push({
        id: "block-" + (blocks.length + 1), type: textbox ? "text" : "shape",
        ...(!textbox ? { shape: shapeKinds[preset] ?? "rectangle" } : {}),
        text, ...(textbox && paragraphs.some((p) => p.bullet !== "none") ? { paragraphs } : {}),
        left: off ? Number(attr(off, "x")) || 0 : width * 0.08,
        top: off ? Number(attr(off, "y")) || 0 : titlePlaceholder ? height * 0.08 : height * Math.min(0.75, 0.23 + blocks.length * 0.12),
        width: positive(attr(ext, "cx"), width * 0.84), height: positive(attr(ext, "cy"), titlePlaceholder ? height * 0.15 : height * 0.25),
        rotation: (Number(attr(transform, "rot")) || 0) / 60000,
        style, ...(fill ? { fill } : textbox ? {} : { fill: "#ffffff" }), ...(stroke ? textbox ? { outlineColor: stroke } : { stroke } : {}),
      });
    }
    const background = solid(child(child(cs, "bg"), "bgPr"));
    const notes = readNotes(archive, path);
    slides.push({ id: "slide-" + (slides.length + 1), title: "", layout: "blank", blocks, widthEmu: width, heightEmu: height, backgroundColor: background ?? "#ffffff", ...(notes ? { notes } : {}) });
  }
  if (!slides.length) throw new Error("Presentation contains no editable slides.");
  return { type: "mrnote.presentation.v1", title, slides };
}

function fill(color: unknown): string {
  return /^#[0-9a-f]{6}$/i.test(String(color)) ? `<a:solidFill><a:srgbClr val="${String(color).slice(1)}"/></a:solidFill>` : "<a:noFill/>";
}
const group = '<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>';
const colorMap = '<p:clrMap accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" bg1="lt1" bg2="lt2" tx1="dk1" tx2="dk2" hlink="hlink" folHlink="folHlink"/>';
const override = "<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>";

function notesPlaceholder(type: "sldImg" | "body", content: string, geometry = ""): string {
  const isBody = type === "body";
  const index = isBody ? 3 : 2;
  const name = isBody ? "Speaker Notes" : "Slide Image";
  const paragraphs = content.split(/\r\n?|\n/).map((line) => `<a:p><a:r><a:t>${esc(line)}</a:t></a:r></a:p>`).join("");
  return `<p:sp><p:nvSpPr><p:cNvPr id="${index}" name="${name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="${type}" idx="${index}"/></p:nvPr></p:nvSpPr><p:spPr>${geometry}</p:spPr>${isBody ? `<p:txBody><a:bodyPr/><a:lstStyle/>${paragraphs}</p:txBody>` : ""}</p:sp>`;
}

function addNotesMaster(parts: Parts, types: Record<string, string>) {
  const bounds = (y: number, height: number) => `<a:xfrm><a:off x="685800" y="${y}"/><a:ext cx="5486400" cy="${height}"/></a:xfrm>`;
  const image = notesPlaceholder("sldImg", "", bounds(914400, 3086100));
  const notes = notesPlaceholder("body", "", bounds(4343400, 3886200));
  const path = "ppt/notesMasters/notesMaster1.xml";
  parts[path] = `<p:notesMaster ${namespaces}><p:cSld><p:spTree>${group}${image}${notes}</p:spTree></p:cSld>${colorMap}</p:notesMaster>`;
  parts["ppt/notesMasters/_rels/notesMaster1.xml.rels"] = relationships([{ id: "rId1", type: "theme", target: "../theme/theme1.xml" }]);
  types[path] = BASE + "notesMaster+xml";
}

function shapeXml(block: Block, index: number, width: number, height: number): string {
  if (!["text", "shape"].includes(block.type)) return "";
  const style = block.style ?? {};
  const left = Math.round(Number(block.left) || 0), top = Math.round(Number(block.top) || 0);
  const geometry = Object.keys(shapeKinds).find((key) => shapeKinds[key] === block.shape) ?? "rect";
  const stroke = block.type === "shape" ? block.stroke : block.outlineColor;
  const align = ({ left: "l", center: "ctr", right: "r", justify: "just" } as Record<string, string>)[style.align ?? ""] ?? (block.type === "shape" ? "ctr" : "l");
  const anchor = ({ top: "t", middle: "ctr", bottom: "b" } as Record<string, string>)[style.verticalAlign ?? ""] ?? (block.type === "shape" ? "ctr" : "t");
  const paragraphs = block.paragraphs?.length ? block.paragraphs : String(block.text ?? "").split("\n").map((text) => ({ text, bullet: "none", level: 0 }));
  const body = paragraphs.map((p) => `<a:p><a:pPr algn="${align}" lvl="${Math.max(0, Math.min(8, p.level ?? 0))}">${p.bullet === "bullet" ? '<a:buChar char="•"/>' : p.bullet === "number" ? '<a:buAutoNum type="arabicPeriod"/>' : "<a:buNone/>"}</a:pPr><a:r><a:rPr lang="en-US" sz="${Math.round(positive(style.fontSize, 24) * 75)}" b="${style.bold ? 1 : 0}" i="${style.italic ? 1 : 0}" u="${style.underline ? "sng" : "none"}">${fill(style.color ?? "#000000")}${style.fontFamily ? `<a:latin typeface="${esc(style.fontFamily)}"/>` : ""}</a:rPr><a:t>${esc(p.text)}</a:t></a:r></a:p>`).join("");
  return `<p:sp><p:nvSpPr><p:cNvPr id="${index + 2}" name="Object ${index + 1}"/><p:cNvSpPr${block.type === "text" ? ' txBox="1"' : ""}/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm rot="${Math.round((block.rotation ?? 0) * 60000)}"><a:off x="${left}" y="${top}"/><a:ext cx="${positive(block.width, width * 0.8)}" cy="${positive(block.height, height * 0.2)}"/></a:xfrm><a:prstGeom prst="${geometry}"><a:avLst/></a:prstGeom>${fill(block.fill)}<a:ln>${fill(stroke)}</a:ln></p:spPr><p:txBody><a:bodyPr wrap="square" anchor="${anchor}"/><a:lstStyle/>${body}</p:txBody></p:sp>`;
}

function themeXml(): string {
  const colors = { dk1: "000000", lt1: "FFFFFF", dk2: "203864", lt2: "E7E6E6", accent1: "4472C4", accent2: "ED7D31", accent3: "A5A5A5", accent4: "FFC000", accent5: "5B9BD5", accent6: "70AD47", hlink: "0563C1", folHlink: "954F72" };
  const font = (kind: string) => `<a:${kind}><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:${kind}>`;
  const paint = '<a:solidFill><a:schemeClr val="phClr"/></a:solidFill>';
  return `<a:theme xmlns:a="${A}" name="Office"><a:themeElements><a:clrScheme name="Office">${Object.entries(colors).map(([key, c]) => `<a:${key}><a:srgbClr val="${c}"/></a:${key}>`).join("")}</a:clrScheme><a:fontScheme name="Office">${font("majorFont")}${font("minorFont")}</a:fontScheme><a:fmtScheme name="Office"><a:fillStyleLst>${paint.repeat(3)}</a:fillStyleLst><a:lnStyleLst>${[6350,12700,19050].map((n) => `<a:ln w="${n}">${paint}<a:prstDash val="solid"/></a:ln>`).join("")}</a:lnStyleLst><a:effectStyleLst>${"<a:effectStyle><a:effectLst/></a:effectStyle>".repeat(3)}</a:effectStyleLst><a:bgFillStyleLst>${paint.repeat(3)}</a:bgFillStyleLst></a:fmtScheme></a:themeElements></a:theme>`;
}

export function exportPptx(deck: Deck): Uint8Array {
  const slides = deck.slides as Slide[];
  const width = positive(slides[0]?.widthEmu, WIDTH), height = positive(slides[0]?.heightEmu, HEIGHT);
  const parts: Parts = {}, types: Record<string, string> = {};
  const hasNotes = slides.some((slide) => Boolean(slide.notes));
  const notesMasterId = `rId${slides.length + 2}`;
  slides.forEach((slide, i) => {
    const number = i + 1;
    const path = `ppt/slides/slide${number}.xml`;
    const blocks = slide.blocks ?? [];
    const content = blocks.map((b, n) => shapeXml(b, n, width, height)).join("");
    parts[path] = `<p:sld ${namespaces}><p:cSld><p:bg><p:bgPr>${fill(slide.backgroundColor ?? "#ffffff")}<a:effectLst/></p:bgPr></p:bg><p:spTree>${group}${content}</p:spTree></p:cSld>${override}</p:sld>`;
    const slideRelationships = [{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }];
    if (slide.notes) {
      const notesPath = `ppt/notesSlides/notesSlide${number}.xml`;
      const placeholders = notesPlaceholder("sldImg", "") + notesPlaceholder("body", slide.notes);
      parts[notesPath] = `<p:notes ${namespaces}><p:cSld><p:spTree>${group}${placeholders}</p:spTree></p:cSld>${override}</p:notes>`;
      parts[`ppt/notesSlides/_rels/notesSlide${number}.xml.rels`] = relationships([
        { id: "rId1", type: "notesMaster", target: "../notesMasters/notesMaster1.xml" },
        { id: "rId2", type: "slide", target: `../slides/slide${number}.xml` },
      ]);
      types[notesPath] = BASE + "notesSlide+xml";
      slideRelationships.push({ id: "rId2", type: "notesSlide", target: `../notesSlides/notesSlide${number}.xml` });
    }
    parts[`ppt/slides/_rels/slide${number}.xml.rels`] = relationships(slideRelationships);
    types[path] = BASE + "slide+xml";
  });
  const deckRelationships = [
    { id: "rId1", type: "slideMaster", target: "slideMasters/slideMaster1.xml" },
    ...slides.map((_, i) => ({ id: `rId${i + 2}`, type: "slide", target: `slides/slide${i + 1}.xml` })),
  ];
  let notesMasters = "";
  if (hasNotes) {
    addNotesMaster(parts, types);
    notesMasters = `<p:notesMasterIdLst><p:notesMasterId r:id="${notesMasterId}"/></p:notesMasterIdLst>`;
    deckRelationships.push({ id: notesMasterId, type: "notesMaster", target: "notesMasters/notesMaster1.xml" });
  }
  parts["ppt/presentation.xml"] = `<p:presentation ${namespaces}><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>${notesMasters}<p:sldIdLst>${slides.map((_, i) => `<p:sldId id="${256 + i}" r:id="rId${i + 2}"/>`).join("")}</p:sldIdLst><p:sldSz cx="${width}" cy="${height}" type="custom"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`;
  parts["ppt/_rels/presentation.xml.rels"] = relationships(deckRelationships);
  parts["ppt/slideMasters/slideMaster1.xml"] = `<p:sldMaster ${namespaces}><p:cSld><p:spTree>${group}</p:spTree></p:cSld>${colorMap}<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst><p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles></p:sldMaster>`;
  parts["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = relationships([{ id: "rId1", type: "slideLayout", target: "../slideLayouts/slideLayout1.xml" }, { id: "rId2", type: "theme", target: "../theme/theme1.xml" }]);
  parts["ppt/slideLayouts/slideLayout1.xml"] = `<p:sldLayout ${namespaces} type="blank" preserve="1"><p:cSld name="Blank"><p:spTree>${group}</p:spTree></p:cSld>${override}</p:sldLayout>`;
  parts["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = relationships([{ id: "rId1", type: "slideMaster", target: "../slideMasters/slideMaster1.xml" }]);
  parts["ppt/theme/theme1.xml"] = themeXml();
  Object.assign(types, { "ppt/presentation.xml": BASE + "presentation.main+xml", "ppt/slideMasters/slideMaster1.xml": BASE + "slideMaster+xml", "ppt/slideLayouts/slideLayout1.xml": BASE + "slideLayout+xml", "ppt/theme/theme1.xml": "application/vnd.openxmlformats-officedocument.theme+xml" });
  return packOffice(parts, "ppt/presentation.xml", types);
}
