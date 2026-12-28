// Placing cell elements in a worksheet part: a rewritten cell replaces its <c>; a new cell goes into its <row> in
// column order, and a new row into <sheetData> in row order. <dimension ref> grows over the new cells, and a row's
// spans widens when the row has one. Every other character of the part is kept.
import { columnLetters, columnNumber, type CellAt } from "@agentic-office/types";
import {
  attributesOf,
  childElements,
  elementRange,
  localName,
  prefixBeside,
  tagName,
  TOKEN,
  type XmlSplice,
  type XmlTokens,
} from "../xml/index.ts";
import type { Src } from "../sml/index.ts";

const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export interface Placement {
  readonly at: CellAt;
  /** The <c> element's text. */
  readonly text: string;
  /** The element it replaces, or null for a cell the part does not hold. */
  readonly src: Src | null;
}

interface RowEl {
  readonly el: number;
  readonly row: number;
  readonly cells: readonly { readonly col: number; readonly from: number }[];
}

const REF = /^([A-Za-z]{1,3})(\d{1,7})$/u;

function attr(
  t: XmlTokens,
  i: number,
  name: string,
): { raw: string; from: number; to: number } | null {
  const a = attributesOf(t, i).find((x) => x.name === name);
  return a === undefined ? null : { raw: a.raw, from: a.valueStart, to: a.valueEnd };
}

/** The rows of <sheetData>, numbered as a reader numbers them: a row or cell with no r follows the one before. */
function rowsOf(t: XmlTokens, sheetData: number, prefix: string): RowEl[] {
  const out: RowEl[] = [];
  let r = 0;
  for (const el of childElements(t, sheetData)) {
    if (tagName(t, el) !== `${prefix}row`) continue;
    const n = Number(attr(t, el, "r")?.raw ?? Number.NaN);
    r = Number.isInteger(n) && n > 0 ? n : r + 1;
    let cells: RowEl["cells"] | null = null;
    out.push({ el, row: r, get cells() { return (cells ??= cellsOf(t, el, prefix)); } });
  }
  return out;
}

/** Where each cell of a row begins, by its column. */
function cellsOf(t: XmlTokens, row: number, prefix: string): RowEl["cells"] {
  let col = 0;
  return childElements(t, row).flatMap((c) => {
    if (tagName(t, c) !== `${prefix}c`) return [];
    const m = REF.exec(attr(t, c, "r")?.raw ?? "");
    col = m === null ? col + 1 : columnNumber(m[1] ?? "");
    return [{ col, from: t.start[c] ?? 0 }];
  });
}

const endTagStart = (t: XmlTokens, el: number): number => t.start[t.pair[el] ?? el] ?? 0;

/** A start or empty tag's text up to its closing ">" or "/>". */
function headOf(t: XmlTokens, el: number): string {
  const r = elementRange(t, el);
  const text = t.source.slice(r.from, t.start[el + 1] ?? r.to);
  return text.replace(/\s*\/?>$/u, "");
}

/** The splice that widens a row's spans="a:b" over new columns, or null. */
function spansSplice(t: XmlTokens, row: RowEl, cols: readonly number[]): XmlSplice | null {
  const spans = attr(t, row.el, "spans");
  const m = spans === null ? null : /^(\d+):(\d+)$/u.exec(spans.raw);
  if (spans === null || m === null) return null;
  const lo = Math.min(Number(m[1]), ...cols);
  const hi = Math.max(Number(m[2]), ...cols);
  const next = `${lo}:${hi}`;
  return next === spans.raw ? null : { from: spans.from, to: spans.to, text: next };
}

function intoRow(t: XmlTokens, row: RowEl, adds: readonly Placement[]): XmlSplice[] {
  const sorted = [...adds].sort((a, b) => a.at.col - b.at.col);
  if (t.kind[row.el] === TOKEN.empty) {
    const r = elementRange(t, row.el);
    const head = headOf(t, row.el);
    const name = tagName(t, row.el);
    const spans = spansSplice(
      t,
      row,
      sorted.map((p) => p.at.col),
    );
    const tag = spans === null ? head : spliceIn(head, spans, r.from);
    return [
      { from: r.from, to: r.to, text: `${tag}>${sorted.map((p) => p.text).join("")}</${name}>` },
    ];
  }
  const byOffset = new Map<number, string[]>();
  const end = endTagStart(t, row.el);
  for (const p of sorted) {
    const at = row.cells.find((c) => c.col > p.at.col)?.from ?? end;
    listAt(byOffset, at).push(p.text);
  }
  const out: XmlSplice[] = [...byOffset].map(([at, texts]) => ({
    from: at,
    to: at,
    text: texts.join(""),
  }));
  const spans = spansSplice(
    t,
    row,
    sorted.map((p) => p.at.col),
  );
  if (spans !== null) out.push(spans);
  return out;
}

/** The list a map holds for a key, an empty one put there where it holds none. */
function listAt<K, V>(map: Map<K, V[]>, key: K): V[] {
  const had = map.get(key);
  if (had !== undefined) return had;
  const list: V[] = [];
  map.set(key, list);
  return list;
}

/** A splice applied to a text that starts at `base` in the source. */
function spliceIn(text: string, s: XmlSplice, base: number): string {
  return text.slice(0, s.from - base) + s.text + text.slice(s.to - base);
}

function newRows(
  t: XmlTokens,
  sheetData: number,
  rows: readonly RowEl[],
  adds: ReadonlyMap<number, Placement[]>,
  prefix: string,
): XmlSplice[] {
  const text = (row: number, cells: readonly Placement[]): string =>
    `<${prefix}row r="${row}">${[...cells]
      .sort((a, b) => a.at.col - b.at.col)
      .map((p) => p.text)
      .join("")}</${prefix}row>`;
  const sorted = [...adds].sort(([a], [b]) => a - b);
  if (t.kind[sheetData] === TOKEN.empty) {
    const r = elementRange(t, sheetData);
    const body = sorted.map(([row, cells]) => text(row, cells)).join("");
    return [
      {
        from: r.from,
        to: r.to,
        text: `${headOf(t, sheetData)}>${body}</${tagName(t, sheetData)}>`,
      },
    ];
  }
  const end = endTagStart(t, sheetData);
  const byOffset = new Map<number, string[]>();
  const later = rows.toSorted((a, b) => a.row - b.row);
  let k = 0;
  for (const [row, cells] of sorted) {
    while ((later[k]?.row ?? Infinity) <= row) k++;
    const next = later[k];
    const at = next === undefined ? end : (t.start[next.el] ?? end);
    listAt(byOffset, at).push(text(row, cells));
  }
  return [...byOffset].map(([at, texts]) => ({ from: at, to: at, text: texts.join("") }));
}

/** <dimension ref> grown to cover the new cells; null when it has none or already covers them. */
function dimensionSplice(
  t: XmlTokens,
  adds: readonly Placement[],
  anyCell: boolean,
): XmlSplice | null {
  const dim = childElements(t, t.root).find((k) => localName(tagName(t, k)) === "dimension");
  const ref = dim === undefined ? null : attr(t, dim, "ref");
  if (ref === null || adds.length === 0) return null;
  const [a = "", b = a] = ref.raw.split(":");
  const p = REF.exec(a);
  const q = REF.exec(b);
  if (p === null || q === null) return null;
  let top = Number(p[2]);
  let left = columnNumber(p[1] ?? "");
  let bottom = Number(q[2]);
  let right = columnNumber(q[1] ?? "");
  // A sheet with no cells writes "A1": it is no cell's extent, so the new cells set it.
  if (ref.raw === "A1" && !anyCell) [top, left, bottom, right] = [Infinity, Infinity, 0, 0];
  for (const x of adds) {
    top = Math.min(top, x.at.row);
    bottom = Math.max(bottom, x.at.row);
    left = Math.min(left, x.at.col);
    right = Math.max(right, x.at.col);
  }
  const first = `${columnLetters(left)}${top}`;
  const last = `${columnLetters(right)}${bottom}`;
  const next = first === last ? first : `${first}:${last}`;
  return next === ref.raw ? null : { from: ref.from, to: ref.to, text: next };
}

/** The splices that place every cell. `sheetData` is the part's <sheetData>, whose prefix every row and cell uses. */
export function placeCells(t: XmlTokens, placements: readonly Placement[]): XmlSplice[] {
  const sheetData = childElements(t, t.root).find((k) => localName(tagName(t, k)) === "sheetData");
  if (sheetData === undefined) throw new RangeError("the worksheet part has no <sheetData>");
  const name = tagName(t, sheetData);
  const prefix = name.slice(0, name.length - "sheetData".length);
  const out: XmlSplice[] = [];
  const fresh = new Map<number, Placement[]>();
  for (const p of placements) {
    if (p.src !== null) out.push({ from: p.src.start, to: p.src.end, text: p.text });
    else listAt(fresh, p.at.row).push(p);
  }
  const rows = fresh.size === 0 ? [] : rowsOf(t, sheetData, prefix);
  const elements = new Map(rows.toReversed().map((r) => [r.row, r]));
  const missing = new Map<number, Placement[]>();
  for (const [row, adds] of fresh) {
    const el = elements.get(row);
    if (el === undefined) missing.set(row, adds);
    else for (const x of intoRow(t, el, adds)) out.push(x);
  }
  if (missing.size > 0) for (const s of newRows(t, sheetData, rows, missing, prefix)) out.push(s);
  const dim = dimensionSplice(
    t,
    placements.filter((p) => p.src === null),
    rows.some((r) => r.cells.length > 0),
  );
  if (dim !== null) out.push(dim);
  return out;
}

/** The prefix the part's <sheetData> carries, which a new cell's tag takes. */
export function cellPrefix(t: XmlTokens): string {
  const sheetData = childElements(t, t.root).find((k) => localName(tagName(t, k)) === "sheetData");
  const name = sheetData === undefined ? tagName(t, t.root) : tagName(t, sheetData);
  const local = localName(name);
  return name.slice(0, name.length - local.length);
}

/** A new element of the sheet that names relationship `rid`, as <drawing r:id="rId1"/> does. */
export function relElement(t: XmlTokens, local: string, rid: string): string {
  const own = cellPrefix(t);
  const r = prefixBeside(own, "r");
  return `<${own}${local} xmlns:${r}="${R}" ${r}:id="${rid}"/>`;
}
