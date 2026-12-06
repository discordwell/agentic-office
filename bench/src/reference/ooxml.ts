/// <reference types="node" />
// A package read as stories of blocks, with no anchors, and written with fixed bytes. A block's ordinal and text follow
// these rules, so two readers that keep them agree on what "block 7 of the body" is:
//   ordinal: body-level paragraphs, tables, rows and block-level content controls in document order, from 1. Every
//     paragraph inside a row, nested tables included, shares its row's ordinal.
//   text: the accepted view. Insertions and moved-to text are kept, deletions and moved-from text dropped, a tab is
//     "\t", a line break "\n", hidden runs, field codes, note marks, symbols and drawings give nothing, field results
//     and inline content controls are kept. A row's text is its cells' texts joined by "\t", a cell's its paragraphs'
//     joined by "\n", a table's its rows' joined by "\n". A block-level content control is opaque, and its text is "".
import { createHash } from "node:crypto";
import { unzipSync, zipSync, type Zippable } from "fflate";
import type { Sha256, StoryScope } from "@agentic-office/types";
import { attr, childW, elements, isW, parseXml, W, type XDoc, type XElement } from "./xml.ts";

export interface Package {
  /** Entry names in archive order. */
  readonly names: readonly string[];
  readonly parts: ReadonlyMap<string, Uint8Array>;
}

const utf8 = new TextDecoder("utf-8", { fatal: true });
const encoder = new TextEncoder();

export function sha256(data: Uint8Array | string): Sha256 {
  return createHash("sha256")
    .update(typeof data === "string" ? encoder.encode(data) : data)
    .digest("hex") as Sha256;
}

export function readPackage(bytes: Uint8Array): Package {
  const files = unzipSync(bytes);
  return { names: Object.keys(files), parts: new Map(Object.entries(files)) };
}

/** Fixed entry order, dates and compression: the same parts always give the same bytes. */
export function writePackage(
  names: readonly string[],
  parts: ReadonlyMap<string, Uint8Array>,
): Uint8Array {
  // Local-time fields, so the DOS date in the archive is 1980-01-01 00:00 in every time zone.
  const mtime = new Date(1980, 0, 1, 0, 0, 0);
  const zippable: Zippable = {};
  for (const name of names) {
    const data = parts.get(name);
    if (data === undefined) throw new Error(`package has no part ${name}`);
    zippable[name] = [data, { level: 6, mtime }];
  }
  return zipSync(zippable);
}

export const partXml = (pkg: Package, name: string): XDoc | null => {
  const data = pkg.parts.get(name);
  return data === undefined ? null : parseXml(utf8.decode(data));
};

export const encodeXml = (text: string): Uint8Array => encoder.encode(text);

export type BlockKind = "paragraph" | "table" | "row" | "opaque";
export interface Block {
  readonly story: StoryScope;
  readonly ordinal: number;
  readonly kind: BlockKind;
  readonly el: XElement;
  readonly text: string;
}

/** A run whose own properties carry w:vanish, unless its value turns it off. */
export const hiddenRun = (r: XElement): boolean => {
  const rPr = childW(r, "rPr");
  const vanish = rPr === undefined ? undefined : childW(rPr, "vanish");
  if (vanish === undefined) return false;
  const v = attr(vanish, "val");
  return v === undefined || !["0", "false", "off"].includes(v);
};

function runText(r: XElement): string {
  if (hiddenRun(r)) return "";
  let out = "";
  for (const c of elements(r)) {
    if (c.uri !== W) continue;
    if (c.local === "t") out += c.children.map((t) => (t.kind === "text" ? t.text : "")).join("");
    else if (c.local === "tab") out += "\t";
    else if (c.local === "cr") out += "\n";
    else if (c.local === "noBreakHyphen") out += "\u2011";
    else if (c.local === "br") {
      const type = attr(c, "type");
      if (type === undefined || type === "textWrapping") out += "\n";
    }
  }
  return out;
}

const SKIP_INLINE = new Set(["del", "moveFrom", "rPr", "pPr", "sdtPr", "sdtEndPr", "customXmlPr"]);

/** The accepted-view text of the inline content under `el` (a paragraph or any inline container). */
export function inlineText(el: XElement): string {
  let out = "";
  for (const c of elements(el)) {
    if (c.uri !== W) continue;
    if (c.local === "r") out += runText(c);
    else if (!SKIP_INLINE.has(c.local)) out += inlineText(c);
  }
  return out;
}

/** The rows of a table, through any content-control or custom-XML wrapper. */
export function rowsOf(tbl: XElement): XElement[] {
  const out: XElement[] = [];
  const visit = (el: XElement): void => {
    for (const c of elements(el)) {
      if (isW(c, "tr")) out.push(c);
      else if (isW(c, "sdt") || isW(c, "sdtContent") || isW(c, "customXml")) visit(c);
    }
  };
  visit(tbl);
  return out;
}

export function cellsOf(tr: XElement): XElement[] {
  const out: XElement[] = [];
  const visit = (el: XElement): void => {
    for (const c of elements(el)) {
      if (isW(c, "tc")) out.push(c);
      else if (isW(c, "sdt") || isW(c, "sdtContent") || isW(c, "customXml")) visit(c);
    }
  };
  visit(tr);
  return out;
}

/** Paragraphs and tables of a block container (body, cell, note), through custom-XML wrappers. */
function blockChildren(container: XElement): XElement[] {
  const out: XElement[] = [];
  for (const c of elements(container)) {
    if (isW(c, "customXml")) out.push(...blockChildren(c));
    else if (isW(c, "p") || isW(c, "tbl") || isW(c, "sdt")) out.push(c);
  }
  return out;
}

function cellText(tc: XElement): string {
  return blockChildren(tc)
    .flatMap((b) => (isW(b, "p") ? [inlineText(b)] : isW(b, "tbl") ? [tableText(b)] : []))
    .join("\n");
}
const rowText = (tr: XElement): string => cellsOf(tr).map(cellText).join("\t");
const tableText = (tbl: XElement): string => rowsOf(tbl).map(rowText).join("\n");

/** The blocks of one story container, numbered from `start`. */
export function containerBlocks(container: XElement, story: StoryScope, start = 1): Block[] {
  const out: Block[] = [];
  let ordinal = start - 1;
  // Everything inside a row shares the row's ordinal, nested tables and their rows included.
  const inRow = (cellContainer: XElement, rowOrdinal: number): void => {
    for (const b of blockChildren(cellContainer)) {
      if (isW(b, "p"))
        out.push({ story, ordinal: rowOrdinal, kind: "paragraph", el: b, text: inlineText(b) });
      else if (isW(b, "tbl")) table(b, rowOrdinal);
    }
  };
  const table = (tbl: XElement, nestedIn: number | null): void => {
    const own = nestedIn ?? ++ordinal;
    out.push({ story, ordinal: own, kind: "table", el: tbl, text: tableText(tbl) });
    for (const tr of rowsOf(tbl)) {
      const rowOrdinal = nestedIn ?? ++ordinal;
      out.push({ story, ordinal: rowOrdinal, kind: "row", el: tr, text: rowText(tr) });
      for (const tc of cellsOf(tr)) inRow(tc, rowOrdinal);
    }
  };
  for (const b of blockChildren(container)) {
    if (isW(b, "p"))
      out.push({ story, ordinal: ++ordinal, kind: "paragraph", el: b, text: inlineText(b) });
    else if (isW(b, "tbl")) table(b, null);
    else out.push({ story, ordinal: ++ordinal, kind: "opaque", el: b, text: "" });
  }
  return out;
}

const NOTE_SEPARATORS = new Set(["separator", "continuationSeparator", "continuationNotice"]);

/** The notes or comments of a part, each with its id, separators left out. */
export function notesOf(root: XElement, local: "footnote" | "endnote" | "comment"): XElement[] {
  return elements(root).filter((n) => {
    if (!isW(n, local)) return false;
    const type = attr(n, "type");
    return type === undefined || !NOTE_SEPARATORS.has(type);
  });
}

/** Header and footer part names in the order the body's section properties reference them. */
export function headerFooterParts(
  pkg: Package,
  body: XElement,
): {
  readonly headers: readonly string[];
  readonly footers: readonly string[];
} {
  const rels = partXml(pkg, "word/_rels/document.xml.rels");
  const target = new Map<string, string>();
  for (const rel of rels === null ? [] : elements(rels.root)) {
    const id = rel.attrs.find((a) => a.local === "Id")?.value;
    const t = rel.attrs.find((a) => a.local === "Target")?.value;
    if (id !== undefined && t !== undefined)
      target.set(id, t.startsWith("/") ? t.slice(1) : `word/${t}`);
  }
  const headers: string[] = [];
  const footers: string[] = [];
  const visit = (el: XElement): void => {
    for (const c of elements(el)) {
      if (isW(c, "headerReference") || isW(c, "footerReference")) {
        const id = c.attrs.find((a) => a.local === "id" && a.uri.endsWith("/relationships"))?.value;
        const part = id === undefined ? undefined : target.get(id);
        const list = isW(c, "headerReference") ? headers : footers;
        if (part !== undefined && !list.includes(part)) list.push(part);
      } else visit(c);
    }
  };
  visit(body);
  return { headers, footers };
}

/** Every story's blocks: body, hdr1.., ftr1.., fn, en, cmt. */
export function packageBlocks(pkg: Package): Block[] {
  const doc = partXml(pkg, "word/document.xml");
  const body = doc === null ? undefined : childW(doc.root, "body");
  if (body === undefined) throw new Error("word/document.xml has no body");
  const out = containerBlocks(body, "body");
  const { headers, footers } = headerFooterParts(pkg, body);
  const hf = (parts: readonly string[], prefix: "hdr" | "ftr"): void =>
    parts.forEach((part, i) => {
      const x = partXml(pkg, part);
      if (x !== null) out.push(...containerBlocks(x.root, `${prefix}${i + 1}` as StoryScope));
    });
  hf(headers, "hdr");
  hf(footers, "ftr");
  const notes = (
    part: string,
    local: "footnote" | "endnote" | "comment",
    story: StoryScope,
  ): void => {
    const x = partXml(pkg, part);
    if (x === null) return;
    let next = 1;
    for (const n of notesOf(x.root, local)) {
      const blocks = containerBlocks(n, story, next);
      out.push(...blocks);
      next = (blocks.at(-1)?.ordinal ?? next - 1) + 1;
    }
  };
  notes("word/footnotes.xml", "footnote", "fn");
  notes("word/endnotes.xml", "endnote", "en");
  notes("word/comments.xml", "comment", "cmt");
  return out;
}
