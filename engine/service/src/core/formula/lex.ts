// Scanners for the pieces of a formula: strings, numbers, structured brackets, sheet prefixes and what a reference
// names. Each returns where its piece ends, or null when the text there is not that piece.
import { MAX_COLS, MAX_ROWS } from "@agentic-office/types";
import { isIdentPart, isIdentStart, scanIdent, scanSheetName } from "./chars.ts";
import type { CellText, Corner, Prefix, Target } from "./syntax.ts";

const NUMBER = /(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?/y;
// Leading zeros are not a row Excel writes, so "A01" reads as a name and prints back as written.
const CELL = /(\$?)([A-Za-z]{1,3})(\$?)([1-9]\d{0,6})/y;
const COL = /(\$?)([A-Za-z]{1,3})/y;
const ROW = /(\$?)([1-9]\d{0,6})/y;
const REF_ERROR = /#REF!/iy;

/** The end of the string literal that opens at `at`, or -1. "" inside it is one quote. */
export function scanString(text: string, at: number): number {
  let i = at + 1;
  while (i < text.length) {
    if (text[i] === '"') {
      if (text[i + 1] !== '"') return i + 1;
      i += 2;
    } else i++;
  }
  return -1;
}

export function scanNumber(text: string, at: number): number {
  NUMBER.lastIndex = at;
  return NUMBER.test(text) ? NUMBER.lastIndex : -1;
}

/** The end of the bracket group that opens at `at`. "'" escapes the next character inside it. */
export function scanStructured(text: string, at: number): number | null {
  let depth = 0;
  for (let i = at; i < text.length; i++) {
    const c = text[i];
    if (c === "'") i++;
    else if (c === "[") depth++;
    else if (c === "]" && --depth === 0) return i + 1;
  }
  return null;
}

function columnOf(letters: string): number {
  let n = 0;
  for (let i = 0; i < letters.length; i++) n = n * 26 + ((letters.charCodeAt(i) | 0x20) - 0x60);
  return n;
}

function bounded(text: string, end: number): boolean {
  const c = text.charCodeAt(end);
  return !isIdentPart(c) && c !== 0x28 && c !== 0x5b && c !== 0x21;
}

function cellAt(
  text: string,
  at: number,
): { readonly cell: CellText; readonly end: number } | null {
  CELL.lastIndex = at;
  const m = CELL.exec(text);
  if (m === null) return null;
  const col = columnOf(m[2] ?? "");
  const row = Number(m[4]);
  if (col > MAX_COLS || row > MAX_ROWS) return null;
  return {
    cell: { col: { n: col, abs: m[1] === "$" }, row: { n: row, abs: m[3] === "$" } },
    end: CELL.lastIndex,
  };
}

function lineAt(
  re: RegExp,
  text: string,
  at: number,
  max: number,
): { readonly c: Corner; readonly end: number } | null {
  re.lastIndex = at;
  const m = re.exec(text);
  if (m === null) return null;
  const n = re === COL ? columnOf(m[2] ?? "") : Number(m[2]);
  return n > max ? null : { c: { n, abs: m[1] === "$" }, end: re.lastIndex };
}

/** "A:C" or "5:7", whole lines. */
function lines(text: string, at: number): { readonly target: Target; readonly end: number } | null {
  for (const [re, kind, max] of [
    [COL, "cols", MAX_COLS],
    [ROW, "rows", MAX_ROWS],
  ] as const) {
    const a = lineAt(re, text, at, max);
    if (a === null || text[a.end] !== ":") continue;
    const b = lineAt(re, text, a.end + 1, max);
    if (b !== null && bounded(text, b.end)) return { target: { kind, a: a.c, b: b.c }, end: b.end };
  }
  return null;
}

/** A cell, an area, whole rows or columns, #REF!, a name or a structured reference, starting at `at`. */
export function scanTarget(
  text: string,
  at: number,
): { readonly target: Target; readonly end: number } | null {
  REF_ERROR.lastIndex = at;
  if (REF_ERROR.test(text))
    return {
      target: { kind: "error", raw: text.slice(at, REF_ERROR.lastIndex) },
      end: REF_ERROR.lastIndex,
    };
  const a = cellAt(text, at);
  if (a !== null && text[a.end] === ":") {
    const b = cellAt(text, a.end + 1);
    if (b !== null && bounded(text, b.end))
      return { target: { kind: "area", a: a.cell, b: b.cell }, end: b.end };
  }
  if (a !== null && bounded(text, a.end))
    return { target: { kind: "cell", a: a.cell }, end: a.end };
  const whole = lines(text, at);
  if (whole !== null) return whole;
  if (!isIdentStart(text.charCodeAt(at))) return null;
  const end = scanIdent(text, at);
  const name = text.slice(at, end);
  if (text[end] === "[") {
    const s = scanStructured(text, end);
    return s === null
      ? null
      : { target: { kind: "structured", table: name, body: text.slice(end, s) }, end: s };
  }
  return text[end] === "(" ? null : { target: { kind: "name", name }, end };
}

function quotedEnd(text: string, at: number): number {
  for (let i = at + 1; i < text.length; i++) {
    if (text[i] !== "'") continue;
    if (text[i + 1] !== "'") return i;
    i++;
  }
  return -1;
}

/** The book and sheets inside quotes: "[1]FY 27", "C:\Docs\[Rates.xlsx]Rates", "Jan:Dec". */
function insideQuotes(inner: string): Prefix {
  const close = inner.startsWith("[") ? inner.indexOf("]") : inner.lastIndexOf("]");
  const book = close < 0 ? null : inner.slice(0, close + 1);
  const rest = inner.slice(close + 1);
  const colon = rest.indexOf(":");
  if (rest === "") return { book, first: null, last: null, quoted: true };
  return colon < 0
    ? { book, first: rest, last: null, quoted: true }
    : { book, first: rest.slice(0, colon), last: rest.slice(colon + 1), quoted: true };
}

/** A sheet prefix through its "!": quoted, or [n]Sheet, Sheet, Jan:Dec, [n] alone before a name, or nothing at all. */
export function scanPrefix(
  text: string,
  at: number,
): { readonly prefix: Prefix; readonly end: number } | null {
  if (text[at] === "'") {
    const close = quotedEnd(text, at);
    if (close < 0 || text[close + 1] !== "!") return null;
    return {
      prefix: insideQuotes(text.slice(at + 1, close).replaceAll("''", "'")),
      end: close + 2,
    };
  }
  if (text[at] === "!") return { prefix: { book: null, first: "", last: null, quoted: false }, end: at + 1 };
  let i = at;
  let book: string | null = null;
  if (text[i] === "[") {
    const close = text.indexOf("]", i);
    if (close < 0 || text.lastIndexOf("[", close) !== i) return null;
    book = text.slice(i, close + 1);
    i = close + 1;
  }
  const firstEnd = scanSheetName(text, i);
  const first = firstEnd > i ? text.slice(i, firstEnd) : null;
  let last: string | null = null;
  i = firstEnd;
  if (first !== null && text[i] === ":") {
    const lastEnd = scanSheetName(text, i + 1);
    if (lastEnd === i + 1 || text[lastEnd] !== "!") return null;
    last = text.slice(i + 1, lastEnd);
    i = lastEnd;
  }
  if (text[i] !== "!" || (first === null && book === null)) return null;
  return { prefix: { book, first, last, quoted: false }, end: i + 1 };
}
