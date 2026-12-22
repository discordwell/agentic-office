// What a formula reads of the rows a sort moves, and its text once they moved.
import { printWith, refText, tokenizeFormula, type CellText, type Corner, type RefToken, type Tokens } from "../../formula/index.ts";
import { MAX_ROWS, type SheetKey } from "@agentic-office/types";
import type { Box } from "./box.ts";

/** The part of a box a reference is held against. */
export type Rows = Pick<Box, "top" | "bottom" | "left" | "right"> & {
  readonly sheet: { readonly key: SheetKey; readonly name: string };
};
export interface Read {
  readonly first: number;
  readonly last: number;
  readonly left: number;
  readonly right: number;
  /** It names its first row by a `$`: that row and no other, wherever the formula goes. */
  readonly pinned: boolean;
}

const ordered = (a: Corner, b: Corner): readonly [number, number] => (a.n <= b.n ? [a.n, b.n] : [b.n, a.n]);
const ALL_COLS = [1, 16_384] as const;

function spanOf(k: RefToken): { rows: readonly [number, number]; cols: readonly [number, number] } | null {
  const t = k.target;
  switch (t.kind) {
    case "cell":
      return { rows: [t.a.row.n, t.a.row.n], cols: [t.a.col.n, t.a.col.n] };
    case "area":
      return { rows: ordered(t.a.row, t.b.row), cols: ordered(t.a.col, t.b.col) };
    case "rows":
      return { rows: ordered(t.a, t.b), cols: ALL_COLS };
    case "cols":
      return { rows: [1, MAX_ROWS], cols: ordered(t.a, t.b) };
    default:
      return null;
  }
}

/** A reference's first corner, "D$5" of "D$5:D9". */
const targetStart = (k: RefToken): string => refText(null, k.target).replace(/:.*$/u, "");

/** The cells a reference of a formula on sheet `host` names, where some of them are among the rows; else null. */
export function readOf(k: RefToken, box: Rows, host: SheetKey): Read | null {
  const p = k.prefix;
  if (p === null ? host !== box.sheet.key : p.book !== null || p.last !== null || p.first?.toLowerCase() !== box.sheet.name.toLowerCase())
    return null;
  const s = spanOf(k);
  if (s === null) return null;
  const [[first, last], [left, right]] = [s.rows, s.cols];
  const meets = first <= box.bottom && last >= box.top && left <= box.right && right >= box.left;
  return meets ? { first, last, left, right, pinned: /\$\d/u.test(targetStart(k)) } : null;
}

export function tokensIn(stored: string): Tokens | null {
  const t = tokenizeFormula(stored);
  return t.ok ? t.tokens : null;
}

export const refsIn = (stored: string): RefToken[] =>
  (tokensIn(stored)?.list ?? []).filter((k): k is RefToken => k.kind === "ref");

/** The formula with each reference to cells of one of the rows naming the row `to` gives, null for one that stays. */
export function following(
  stored: string,
  box: Rows,
  host: SheetKey,
  to: (row: number, read: Read) => number | null,
): string {
  const tokens = tokensIn(stored);
  if (tokens === null) return stored;
  return printWith(tokens, (k) => {
    const read = readOf(k, box, host);
    const n = read === null || read.first !== read.last ? null : to(read.first, read);
    if (n === null) return null;
    const row = (c: Corner): Corner => ({ ...c, n });
    const cell = (c: CellText): CellText => ({ ...c, row: row(c.row) });
    const t = k.target;
    if (t.kind === "cell") return refText(k.prefix, { ...t, a: cell(t.a) });
    if (t.kind === "area") return refText(k.prefix, { ...t, a: cell(t.a), b: cell(t.b) });
    return t.kind === "rows" ? refText(k.prefix, { ...t, a: row(t.a), b: row(t.b) }) : null;
  });
}
