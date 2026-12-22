/*! MR Office - https://mroffice.ai | SPDX-License-Identifier: AGPL-3.0-only */
import { unzipSync, zipSync, strToU8 } from "fflate";

export const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PACKAGE_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES = "http://schemas.openxmlformats.org/package/2006/content-types";
export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const P = "http://schemas.openxmlformats.org/presentationml/2006/main";
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
export type Parts = Record<string, string | Uint8Array>;

export function xmlEscape(value: unknown): string {
  return String(value ?? "").replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, "").replace(/[&<>"']/g, (c) => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&apos;" })[c]!);
}

export function elements(node: Element | Document | undefined, name: string): Element[] {
  return node ? Array.from(node.getElementsByTagNameNS("*", name)) : [];
}
export function child(node: Element | undefined, name: string): Element | undefined {
  return node ? Array.from(node.children).find((item) => item.localName === name) : undefined;
}
export function children(node: Element | undefined, name: string): Element[] {
  return node ? Array.from(node.children).filter((item) => item.localName === name) : [];
}
export function attr(node: Element | undefined, name: string): string {
  return node?.getAttribute(name) ?? Array.from(node?.attributes ?? []).find((a) => a.localName === name)?.value ?? "";
}
export function value(node: Element | undefined): string {
  return node?.textContent ?? "";
}
export function relationshipId(node: Element): string {
  return node.getAttributeNS(REL, "id") ?? Array.from(node.attributes).find((a) => a.localName === "id" && a.namespaceURI)?.value ?? "";
}
export function partPath(base: string, target: string): string {
  const segments = (target.startsWith("/") ? target.slice(1) : base.split("/").slice(0, -1).concat(target).join("/")).split("/");
  const path: string[] = [];
  for (const segment of segments) {
    if (segment === "..") path.pop();
    else if (segment && segment !== ".") path.push(segment);
  }
  return path.join("/");
}
export function relPart(path: string): string {
  const slash = path.lastIndexOf("/");
  return path.slice(0, slash + 1) + "_rels/" + path.slice(slash + 1) + ".rels";
}

export class OfficePackage {
  private readonly files: Record<string, Uint8Array>;
  constructor(bytes: Uint8Array) {
    let total = 0;
    this.files = unzipSync(bytes, { filter: (file) => {
      total += file.originalSize;
      if (total > 256 * 1024 * 1024 || file.originalSize > 64 * 1024 * 1024) throw new Error("Office file exceeds the local import size limit.");
      return true;
    } });
    if (!this.files["[Content_Types].xml"]) throw new Error("This is not a valid Office document.");
  }
  read(path: string): Element | undefined {
    const bytes = this.files[path];
    if (!bytes) return undefined;
    const source = new TextDecoder().decode(bytes);
    if (/<!DOCTYPE/i.test(source)) throw new Error("Unsupported XML declaration in Office file.");
    const doc = new DOMParser().parseFromString(source, "application/xml");
    if (doc.getElementsByTagName("parsererror").length) throw new Error("Invalid Office XML: " + path);
    return doc.documentElement;
  }
  relations(path: string) {
    return elements(this.read(path ? relPart(path) : "_rels/.rels"), "Relationship")
      .filter((r) => attr(r, "TargetMode") !== "External")
      .map((r) => ({ id: attr(r, "Id"), type: attr(r, "Type").split("/").pop(), path: partPath(path, attr(r, "Target")) }));
  }
  main(): string {
    const path = this.relations("").find((rel) => rel.type === "officeDocument")?.path;
    if (!path) throw new Error("Missing Office document part.");
    return path;
  }
}

type Relationship = { id: string; type: string; target: string };
export function relationships(items: Relationship[]): string {
  return `<Relationships xmlns="${PACKAGE_REL}">${items.map(({ id, type, target }) => `<Relationship Id="${xmlEscape(id)}" Type="${REL}/${type}" Target="${xmlEscape(target)}"/>`).join("")}</Relationships>`;
}
export function packOffice(parts: Parts, main: string, types: Record<string, string>): Uint8Array {
  const all: Parts = {
    ...parts,
    "_rels/.rels": relationships([{ id: "rId1", type: "officeDocument", target: main }]),
    "[Content_Types].xml": `<Types xmlns="${CONTENT_TYPES}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${Object.entries(types).map(([path, type]) => `<Override PartName="/${xmlEscape(path)}" ContentType="${xmlEscape(type)}"/>`).join("")}</Types>`,
  };
  return zipSync(Object.fromEntries(Object.entries(all).map(([path, data]) => [path, typeof data === "string" ? strToU8(data) : data])), { level: 3 });
}
