// Reading and splicing a worksheet part for the holders: its children by local name, the rows and cells of <sheetData>
// with their numbers as a reader numbers them, an attribute's value range, a cell reference or an sqref as text, and
// the splices that rewrite one attribute, one element's text, or drop an element.
import type { OpenDocument } from "@agentic-office/contracts";
import {
  columnLetters,
  columnNumber,
  formatA1,
  parseA1,
  type Area,
  type PartName,
} from "@agentic-office/types";
import { LazyXml, packagePart, partXml } from "../opc/index.ts";
import type { Pieced } from "../xml/pieces.ts";
import {
  attributesOf,
  childElements,
  decodeAttribute,
  elementRange,
  elementsIn,
  escapeAttribute,
  escapeText,
  localName,
  spliceXml,
  tagName,
  textContent,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";

export function tokensOf(doc: OpenDocument, part: PartName): XmlTokens {
  const read = partXml(doc, part);
  if (read === undefined || !read.ok) throw new RangeError(`${part} does not read`);
  return read.xml.tokens;
}

/** A worksheet part's tokens without its rows: what stands round them. Splices made by them are laid on it by laidRound. */
export function roundTokens(doc: OpenDocument, part: PartName): XmlTokens {
  const xml = packagePart(doc, part)?.xml;
  return xml instanceof LazyXml && xml.isPieced ? xml.round.tokens : tokensOf(doc, part);
}

/** A part's rows in pieces with the text round them, where roundTokens goes by that; null for a part that is taken whole. */
export function roundOf(doc: OpenDocument, part: PartName): Pieced | null {
  const xml = packagePart(doc, part)?.xml;
  return xml instanceof LazyXml && xml.isPieced ? xml.pieced : null;
}

/** The text round a sheet's rows with splices made by roundTokens. */
export function laidRound({ head, tail }: Pieced, splices: readonly XmlSplice[]): Pick<Pieced, "head" | "tail"> {
  if (splices.length === 0) return { head, tail };
  const isBefore = (s: XmlSplice): boolean => s.to <= head.length;
  const behind = splices.filter((s) => !isBefore(s)).map((s) => ({ ...s, from: s.from - head.length, to: s.to - head.length }));
  return { head: spliceXml(head, splices.filter(isBefore)), tail: spliceXml(tail, behind) };
}

export const localOf = (t: XmlTokens, el: number): string => localName(tagName(t, el));

export function childrenNamed(t: XmlTokens, parent: number, local: string): number[] {
  return childElements(t, parent).filter((k) => localOf(t, k) === local);
}

export const childNamed = (t: XmlTokens, parent: number, local: string): number | undefined =>
  childrenNamed(t, parent, local)[0];

export interface AttrAt {
  /** As a reader sees it. */
  readonly value: string;
  readonly from: number;
  readonly to: number;
}

export function attrAt(t: XmlTokens, el: number, name: string): AttrAt | null {
  const a = attributesOf(t, el).find((x) => x.name === name);
  return a === undefined
    ? null
    : { value: decodeAttribute(a.raw), from: a.valueStart, to: a.valueEnd };
}

/** The attribute set to `value`: its value replaced in the quotes it has, or it is written after the tag name. */
export function attrSplice(t: XmlTokens, el: number, name: string, value: string): XmlSplice {
  const a = attrAt(t, el, name);
  if (a !== null) {
    const quote = t.source.charAt(a.from - 1) === "'" ? "'" : '"';
    return { from: a.from, to: a.to, text: escapeAttribute(value, quote) };
  }
  const at = t.nameEnd[el] ?? 0;
  return { from: at, to: at, text: ` ${name}="${escapeAttribute(value)}"` };
}

/** The attribute and the space before it removed; null when the element has none. */
export function attrRemoval(t: XmlTokens, el: number, name: string): XmlSplice | null {
  const a = attrAt(t, el, name);
  if (a === null) return null;
  let from = t.source.lastIndexOf(name, a.from);
  while (from > 0 && /\s/u.test(t.source.charAt(from - 1))) from--;
  return { from, to: a.to + 1, text: "" };
}

export function removal(t: XmlTokens, el: number): XmlSplice {
  const r = elementRange(t, el);
  return { from: r.from, to: r.to, text: "" };
}

/**
 * `items` written last in the root's list `name`, and its count set. A list the root lacks is made before the first of
 * `after` it holds; one that stands empty, as the <definedNames/> of openpyxl and Google Sheets does, is made in its place.
 */
export function listSplices(
  t: XmlTokens,
  name: string,
  items: string,
  after: readonly string[],
  count: number | null = null,
): XmlSplice[] {
  const list = childNamed(t, t.root, name);
  if (list !== undefined && t.kind[list] !== TOKEN.empty) {
    const end = t.start[t.pair[list] ?? list] ?? 0;
    const counted = count === null ? [] : [attrSplice(t, list, "count", String(count))];
    return [...counted, { from: end, to: end, text: items }];
  }
  const root = tagName(t, t.root);
  const tag = `${root.slice(0, root.length - localName(root).length)}${name}`;
  const text = `<${tag}${count === null ? "" : ` count="${count}"`}>${items}</${tag}>`;
  if (list !== undefined) return [{ ...elementRange(t, list), text }];
  const next = after.map((n) => childNamed(t, t.root, n)).find((el) => el !== undefined);
  const at = next === undefined ? (t.start[t.pair[t.root] ?? t.root] ?? 0) : elementRange(t, next).from;
  return [{ from: at, to: at, text }];
}

/** An element's character data, and the range a new text replaces; null for an empty element. */
export function textOf(
  t: XmlTokens,
  el: number,
): { readonly text: string; readonly from: number; readonly to: number } | null {
  if (t.kind[el] !== TOKEN.start) return null;
  const from = t.start[el + 1] ?? 0;
  const to = t.start[t.pair[el] ?? el] ?? from;
  return { text: textContent(t, el), from, to };
}

export const textSplice = (range: { from: number; to: number }, text: string): XmlSplice => ({
  from: range.from,
  to: range.to,
  text: escapeText(text),
});

export interface CellEl {
  readonly el: number;
  readonly row: number;
  readonly col: number;
  /** Its <f>, or undefined. */
  readonly f: number | undefined;
}
export interface RowEl {
  readonly el: number;
  readonly row: number;
  readonly cells: readonly CellEl[];
}

const REF = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/u;

/** A cell reference "D6" as row and column; null for anything else. */
export function cellOfText(text: string): { readonly row: number; readonly col: number } | null {
  const m = REF.exec(text.trim());
  return m === null ? null : { row: Number(m[2]), col: columnNumber(m[1] ?? "") };
}

export const cellText = (row: number, col: number): string => `${columnLetters(col)}${row}`;

/** An area as a part wrote it: `whole` is set for "B:D" or "3:5", and areaText writes it back that way. */
export interface RefArea extends Area {
  readonly whole: "rows" | "cols" | null;
}

/** "D6:F9", "D6", whole columns "B:D" or whole rows "3:5" as an area; null for anything else. */
export function areaOfText(text: string): RefArea | null {
  const p = parseA1(text);
  return p.ok && p.sheet === null ? { ...p.range, whole: p.whole } : null;
}

/** An area as a ref attribute writes it: "D6:F9", "D6" for one cell, or "B:D" and "3:5" when it was read so. */
export function areaText(a: Area & { readonly whole?: "rows" | "cols" | null }): string {
  if (a.whole !== undefined && a.whole !== null) return formatA1(a, null);
  const first = cellText(a.top, a.left);
  return a.top === a.bottom && a.left === a.right
    ? first
    : `${first}:${cellText(a.bottom, a.right)}`;
}

/** The areas of an sqref, "A1:B2 D4"; null when one of them is not an area. */
export function sqrefAreas(sqref: string): RefArea[] | null {
  const out: RefArea[] = [];
  for (const part of sqref.split(/\s+/u)) {
    if (part === "") continue;
    const a = areaOfText(part);
    if (a === null) return null;
    out.push(a);
  }
  return out;
}

/** <sheetData>'s rows and cells, numbered as a reader numbers them: one with no r follows the one before. */
export function rowsOf(t: XmlTokens, sheetData: number): RowEl[] {
  return t.kind[sheetData] === TOKEN.start ? rowsFrom(t, sheetData + 1, t.pair[sheetData] ?? sheetData) : [];
}

/** The rows that begin at the tokens from one to another, which stand in <sheetData>. */
export function rowsFrom(t: XmlTokens, from: number, to: number): RowEl[] {
  const out: RowEl[] = [];
  let r = 0;
  for (const el of elementsIn(t, from, to)) {
    if (localOf(t, el) !== "row") continue;
    const n = Number(attrAt(t, el, "r")?.value ?? Number.NaN);
    r = Number.isInteger(n) && n > 0 ? n : r + 1;
    let col = 0;
    const cells: CellEl[] = [];
    for (const c of childrenNamed(t, el, "c")) {
      const at = cellOfText(attrAt(t, c, "r")?.value ?? "");
      col = at === null ? col + 1 : at.col;
      cells.push({ el: c, row: r, col, f: childNamed(t, c, "f") });
    }
    out.push({ el, row: r, cells });
  }
  return out;
}

/** The part's <sheetData>, which every worksheet has. */
export function sheetDataOf(t: XmlTokens): number {
  const el = childNamed(t, t.root, "sheetData");
  if (el === undefined) throw new RangeError("the worksheet part has no <sheetData>");
  return el;
}
