/// <reference types="node" />
// Parts as namespace-aware trees, on saxes through reference/xml.ts's tree. Strict OOXML's namespaces are mapped
// to the transitional ones by this table, written from ECMA-376 Part 1, so every reader below asks one name.
import { elements, parseXml, textOf, type XDoc, type XElement } from "../../reference/xml.ts";
import type { ReadRefusal } from "./model.ts";

export const NS = {
  main: "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
  r: "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
  a: "http://schemas.openxmlformats.org/drawingml/2006/main",
  c: "http://schemas.openxmlformats.org/drawingml/2006/chart",
  xdr: "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
  pic: "http://schemas.openxmlformats.org/drawingml/2006/picture",
  ext: "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
  custom: "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
  vt: "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
  x14: "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
  xm: "http://schemas.microsoft.com/office/excel/2006/main",
  tc: "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments",
  rels: "http://schemas.openxmlformats.org/package/2006/relationships",
  types: "http://schemas.openxmlformats.org/package/2006/content-types",
} as const;

/** Strict namespace to transitional namespace (ECMA-376 Part 1, Annex A and the Strict schemas). */
const STRICT: ReadonlyMap<string, string> = new Map([
  ["http://purl.oclc.org/ooxml/spreadsheetml/main", NS.main],
  ["http://purl.oclc.org/ooxml/officeDocument/relationships", NS.r],
  ["http://purl.oclc.org/ooxml/drawingml/main", NS.a],
  ["http://purl.oclc.org/ooxml/drawingml/chart", NS.c],
  ["http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing", NS.xdr],
  ["http://purl.oclc.org/ooxml/drawingml/picture", NS.pic],
  ["http://purl.oclc.org/ooxml/officeDocument/extendedProperties", NS.ext],
  ["http://purl.oclc.org/ooxml/officeDocument/customProperties", NS.custom],
  ["http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes", NS.vt],
]);

export class ReadError extends Error {
  readonly reason: ReadRefusal;
  constructor(reason: ReadRefusal, detail: string) {
    super(detail);
    this.reason = reason;
  }
}

export interface Parsed {
  readonly doc: XDoc;
  /** A Strict namespace was mapped somewhere in the part. */
  readonly strict: boolean;
}

const utf8 = new TextDecoder("utf-8", { fatal: true });

function decode(name: string, data: Uint8Array): string {
  try {
    if (data[0] === 0xff && data[1] === 0xfe) return new TextDecoder("utf-16le").decode(data);
    if (data[0] === 0xfe && data[1] === 0xff) return new TextDecoder("utf-16be").decode(data);
    return utf8.decode(data).replace(/^﻿/, "");
  } catch {
    throw new ReadError("xml_malformed", `${name} is not UTF-8 or UTF-16`);
  }
}

function canonical(el: XElement, mapped: { strict: boolean }): void {
  const to = STRICT.get(el.uri);
  if (to !== undefined) {
    el.uri = to;
    mapped.strict = true;
  }
  for (const at of el.attrs) {
    const t = STRICT.get(at.uri);
    if (t !== undefined) (at as { uri: string }).uri = t;
  }
  for (const c of elements(el)) canonical(c, mapped);
}

/** Parses one part. A DOCTYPE anywhere before the root is refused before saxes sees it, so no entity expands. */
export function parsePart(name: string, data: Uint8Array): Parsed {
  const text = decode(name, data);
  const root = text.search(/<[A-Za-z_]/);
  if (/<!DOCTYPE/i.test(root < 0 ? text : text.slice(0, root)))
    throw new ReadError("dtd", `${name} declares a DTD`);
  let doc: XDoc;
  try {
    doc = parseXml(text);
  } catch (error) {
    throw new ReadError("xml_malformed", `${name}: ${String(error).slice(0, 200)}`);
  }
  const mapped = { strict: false };
  canonical(doc.root, mapped);
  return { doc, strict: mapped.strict };
}

export const is = (el: XElement, ns: string, local: string): boolean =>
  el.uri === ns && el.local === local;
export const kids = (el: XElement, ns: string, local: string): XElement[] =>
  elements(el).filter((c) => c.uri === ns && c.local === local);
export const kid = (el: XElement | undefined, ns: string, local: string): XElement | undefined =>
  el === undefined ? undefined : elements(el).find((c) => c.uri === ns && c.local === local);
/** An attribute with no namespace, as SpreadsheetML writes most of them. */
export const at = (el: XElement | undefined, local: string): string | undefined =>
  el?.attrs.find((x) => x.local === local && x.uri === "")?.value;
/** A relationship id attribute, `r:id` and its kin. */
export const rid = (el: XElement | undefined, local = "id"): string | undefined =>
  el?.attrs.find((x) => x.local === local && x.uri === NS.r)?.value;

export const num = (v: string | undefined, fallback: number): number => {
  if (v === undefined || v.trim() === "") return fallback;
  const n = Number(v);
  return Number.isFinite(n) ? n : fallback;
};
/** An xsd:boolean: "1" and "true" are true. */
export const bool = (v: string | undefined, fallback = false): boolean =>
  v === undefined ? fallback : v === "1" || v === "true";

/** Every descendant element with this name, in document order. */
export function descendants(el: XElement, ns: string, local: string): XElement[] {
  const out: XElement[] = [];
  const visit = (e: XElement): void => {
    for (const c of elements(e)) {
      if (c.uri === ns && c.local === local) out.push(c);
      visit(c);
    }
  };
  visit(el);
  return out;
}

/** Canonical JSON with sorted keys: two equal fact sets print the same. */
export function canon(value: unknown): string {
  if (Array.isArray(value)) return `[${value.map(canon).join(",")}]`;
  if (value !== null && typeof value === "object") {
    const entries = Object.entries(value as Record<string, unknown>)
      .filter(([, v]) => v !== undefined)
      .sort(([x], [y]) => (x < y ? -1 : x > y ? 1 : 0));
    return `{${entries.map(([k, v]) => `${JSON.stringify(k)}:${canon(v)}`).join(",")}}`;
  }
  return JSON.stringify(value) ?? "null";
}

/** An element as canonical JSON of its names, attributes and children: what it says, not how it was spelled. */
export function shape(el: XElement): unknown {
  const attrs = Object.fromEntries(
    el.attrs
      .filter((x) => x.uri !== "http://www.w3.org/2000/xmlns/" && x.name !== "xmlns")
      .map((x) => [`${x.uri}|${x.local}`, x.value]),
  );
  const children = el.children.flatMap((c) =>
    c.kind === "text" ? (c.text.trim() === "" ? [] : [c.text]) : [shape(c)],
  );
  return { n: `${el.uri}|${el.local}`, a: attrs, c: children };
}

export { elements, textOf, type XElement };
