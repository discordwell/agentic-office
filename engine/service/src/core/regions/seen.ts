// What detection looks at in a cell as one number: whether it is filled, its kind for typing a column, and whether it
// holds words. A list of a million cells is gone through several times to find where it begins and ends, and no cell of it
// is made for that. cells() of a scope gives those of the few rows that more is asked of.
import { FORMULA, HOLDS, HOLDS_BITS, once, type CellModel, type CellRows, type SharedStrings, type StyleTable } from "../sml/index.ts";
import type { XfIndex } from "@agentic-office/types";
import { dateFormat, isFilled, textOf, type CellKind } from "./grid.ts";
import { textKind, typingKind, type TypingKind } from "./typing.ts";

/** The kinds in the low bits of a cell's number; 0 for a cell that is not filled. */
const KINDS: readonly (TypingKind | null)[] = [null, "number", "date", "text", "bool", "error", "missing"];
const CODES = Object.fromEntries(KINDS.flatMap((k, n) => (k === null ? [] : [[k, n]]))) as Record<TypingKind, number>;
const KIND_BITS = 7;
/** It holds a text that is not blank. */
const WORDS = 8;
/** Its formula calls a function that makes one figure of many. */
const SUMS = 16;

export const isSeen = (code: number): boolean => code !== 0;
export const hasWords = (code: number): boolean => (code & WORDS) !== 0;
export const sums = (code: number): boolean => (code & SUMS) !== 0;
/** The kinds of a column's cells in one number, a bit for each. */
export const kindBit = (code: number): number => 1 << (code & KIND_BITS);
export const bitOf = (kind: TypingKind): number => 1 << CODES[kind];
/** typingKind of a filled cell. */
export const typingSeen = (code: number): TypingKind => KINDS[code & KIND_BITS] ?? "number";
/** kindOf of a filled cell: a mark and a number's text are texts. */
export const kindSeen = (code: number): CellKind => (hasWords(code) ? "text" : (typingSeen(code) as CellKind));

/** The cells of a piece of rows by place, as its columns have them, each with its number. */
export interface Seen {
  readonly rows: ArrayLike<number>;
  /** Where each row's cells begin: one more at the end. */
  readonly first: ArrayLike<number>;
  readonly cols: ArrayLike<number>;
  readonly xfs: ArrayLike<number>;
  readonly codes: Uint8Array;
  /** The rows that hold a filled cell. */
  readonly filled: readonly number[];
}

const AGGREGATES: ReadonlySet<string> = new Set(["SUM", "SUBTOTAL", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "AGGREGATE"]);
/** Whether a formula makes one figure of many: a total's does. */
export const isAggregate = (functions: readonly string[]): boolean => functions.some((f) => AGGREGATES.has(f));

const wordsCode = (s: string): number => {
  const text = s.trim();
  return text === "" ? 0 : CODES[textKind(text)] | WORDS;
};

/** The number of each shared string, found out as it is first met; 255 for one not met. */
const NOT_MET = 255;
const sharedCodes = (strings: SharedStrings): Uint8Array => once(strings, "seen", [], () => new Uint8Array(strings.unique).fill(NOT_MET));

function filledIn(rows: ArrayLike<number>, first: ArrayLike<number>, codes: Uint8Array): number[] {
  const out: number[] = [];
  for (let k = 0; k < rows.length; k++)
    for (let n = first[k] ?? 0; n < (first[k + 1] ?? 0); n++)
      if (codes[n] !== 0) {
        out.push(rows[k] ?? 0);
        break;
      }
  return out;
}

/** The cells of a piece as detection looks at them. */
export const seenIn = (p: CellRows, styles: StyleTable): Seen => once(p, "seen", [styles], () => seenAnew(p, styles));

function seenAnew(p: CellRows, styles: StyleTable): Seen {
  const { columns: c, strings } = p;
  if (c === undefined || strings === undefined) return seenOfCells(p, styles);
  const codes = new Uint8Array(c.count);
  const shared = sharedCodes(strings);
  for (let n = 0; n < codes.length; n++) {
    const kind = c.kinds[n] ?? 0;
    const v = c.values[n] ?? 0;
    let code = 0;
    let isBlank = false;
    switch (kind & HOLDS_BITS) {
      case HOLDS.number:
        code = dateFormat(styles, (c.xfs[n] ?? 0) as XfIndex) ? CODES.date : CODES.number;
        break;
      case HOLDS.shared: {
        if (v < 0 || v >= strings.unique) break;
        const known = shared[v] ?? NOT_MET;
        code = known === NOT_MET ? (shared[v] = wordsCode(strings.text(v) ?? "")) : known;
        isBlank = code === 0;
        break;
      }
      case HOLDS.text:
        code = wordsCode(c.texts[v] ?? "");
        isBlank = code === 0;
        break;
      case HOLDS.bool:
        code = CODES.bool;
        break;
      case HOLDS.error:
        code = CODES.error;
        break;
    }
    // A formula fills its cell whatever it comes to: with no value it reads as a number, with a blank text as a text.
    if (code === 0 && (kind & FORMULA) !== 0) code = isBlank ? CODES.text : CODES.number;
    codes[n] = code;
  }
  for (const [form, places] of p.forms ?? []) if (isAggregate(form.functions)) for (const n of places) codes[n] = (codes[n] ?? 0) | SUMS;
  return { rows: c.rows, first: c.first, cols: c.cols, xfs: c.xfs, codes, filled: filledIn(c.rows, c.first, codes) };
}

/** The place of a cell in the row at place `k`; -1 for none. */
export function placeOf({ first, cols }: Seen, k: number, col: number): number {
  let [low, high] = [first[k] ?? 0, (first[k + 1] ?? 0) - 1];
  while (low <= high) {
    const mid = (low + high) >> 1;
    const c = cols[mid] ?? 0;
    if (c === col) return mid;
    if (c < col) low = mid + 1;
    else high = mid - 1;
  }
  return -1;
}

/** The text of a cell that has words, trimmed. */
export function textAt({ columns: c, strings, get }: CellRows, n: number, row: number, col: number): string {
  if (c === undefined || strings === undefined) return textOf(get(row, col)) ?? "";
  const v = c.values[n] ?? 0;
  return (((c.kinds[n] ?? 0) & HOLDS_BITS) === HOLDS.text ? (c.texts[v] ?? "") : (strings.text(v) ?? "")).trim();
}

/** The same of cells that are no file's own. */
function seenOfCells(p: CellRows, styles: StyleTable): Seen {
  const rows = p.rowNumbers();
  const cells = rows.map((r) => p.row(r));
  const all = cells.flat();
  const first = [0];
  for (const of of cells) first.push((first.at(-1) ?? 0) + of.length);
  const code = (c: CellModel): number => (isFilled(c) ? CODES[typingKind(c, styles)] | (textOf(c) === null ? 0 : WORDS) | (isAggregate(c.formula?.functions ?? []) ? SUMS : 0) : 0);
  const codes = Uint8Array.from(all, code);
  return { rows, first, cols: all.map((c) => c.at.col), xfs: all.map((c) => c.xf), codes, filled: filledIn(rows, first, codes) };
}
