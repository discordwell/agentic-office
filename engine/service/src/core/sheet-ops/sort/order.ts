// The order of a block's rows by the columns a sort names, as Excel orders them: numbers and dates, then words, then
// FALSE and TRUE, then errors, the other way round for a falling column, with empty cells last both ways and rows
// alike in every column in the order they had. A column whose every word is a month's name goes by the year.
import type { SortRows } from "@agentic-office/types";
import { compareTexts } from "../../calc/text-order.ts";
import { valueOf } from "../../regions/grid.ts";
import type { CellModel } from "../../sml/index.ts";
import type { Box } from "./box.ts";

type Key = { readonly rank: number; readonly n: number; readonly s: string };
const EMPTY: Key = { rank: 9, n: 0, s: "" };

const MONTHS = "jan feb mar apr may jun jul aug sep oct nov dec".split(" ");
const FULL = "january february march april may june july august september october november december".split(" ");
/** The month a word names, whole or by its first three letters, from 0; -1 for none. */
function monthOf(s: string): number {
  const word = s.trim().toLowerCase();
  return Math.max(MONTHS.indexOf(word), FULL.indexOf(word));
}

function keyOf(c: CellModel | undefined): Key {
  const v = c === undefined ? null : valueOf(c);
  if (v === null) return EMPTY;
  switch (v.kind) {
    case "number":
      return { rank: 0, n: v.n, s: "" };
    case "text":
      return v.s.trim() === "" ? EMPTY : { rank: 1, n: 0, s: v.s };
    case "bool":
      return { rank: 2, n: v.b ? 1 : 0, s: "" };
    case "error":
      return { rank: 3, n: 0, s: "" };
  }
}

function columnKeys(box: Box, col: number): Key[] {
  const keys = box.rows.map((row) => keyOf(box.sheet.cells.get(row, col)));
  const words = keys.filter((k) => k !== EMPTY);
  const months = words.length > 1 && words.every((k) => k.rank === 1 && monthOf(k.s) >= 0);
  return months ? keys.map((k) => (k === EMPTY ? k : { rank: 0, n: monthOf(k.s), s: "" })) : keys;
}

const compare = (a: Key, b: Key): number => a.rank - b.rank || a.n - b.n || compareTexts(a.s, b.s);

/** The rows as the sort leaves them: the row that goes first, the one that goes second, and so on. */
export function rowsInOrder(box: Box, by: SortRows["by"]): number[] {
  const keys = by.map((k) => ({ keys: columnKeys(box, k.col), descending: k.descending }));
  const places = box.rows.map((_, k) => k);
  places.sort((a, b) => {
    for (const { keys: of, descending } of keys) {
      const [x, y] = [of[a] ?? EMPTY, of[b] ?? EMPTY];
      const d = x === EMPTY || y === EMPTY ? x.rank - y.rank : descending ? compare(y, x) : compare(x, y);
      if (d !== 0) return d;
    }
    return a - b;
  });
  return places.map((k) => box.rows[k] ?? 0);
}
