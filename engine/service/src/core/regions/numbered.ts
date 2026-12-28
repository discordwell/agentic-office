// Region detection, a header row of numbers: 1 to 12 over the wells of a plate, the weeks of a plan, the bands of a
// price list. Whole numbers side by side, each one more than the last, head their columns where the row holds nothing
// else but headings, and the rows right under it each begin with a label, in the first heading's column or, where the
// corner is empty, beside the first number. A row that begins with a word may be one of a list, "Finch | 1 | 2 | 3":
// it heads one where it has five numbers, a look of its own, or no number under it. The counts are inferred.
import type { CellModel, StyleTable } from "../sml/model.ts";
import type { Scope } from "./detect.ts";
import { isHeading, kindOf, textOf, valueOf } from "./grid.ts";
import { apart } from "./grid-rows.ts";
import { typingKind } from "./typing.ts";

const NUMBERS = 3;
const NUMBERS_ENOUGH = 5;
const LABELED_ROWS = 2;
/** The rows under a row of numbers that are looked at for their labels. */
export const LOOKED_AT = 5;

/** A cell's whole number, typed as a number or as text, or null. */
export function wholeOf(c: CellModel, styles: StyleTable): number | null {
  const v = valueOf(c);
  if (v?.kind === "text") return /^\d{1,4}$/u.test(v.s.trim()) ? Number(v.s) : null;
  return v?.kind === "number" && Number.isInteger(v.n) && kindOf(c, styles) === "number" ? v.n : null;
}
const whole = (s: Scope, c: CellModel): number | null => wholeOf(c, s.grid.styles);

/** Whether each cell's whole number is one more than the one before. */
function counts(s: Scope, cells: readonly CellModel[]): boolean {
  const n = cells.map((c) => whole(s, c));
  return n.every((x, k) => x !== null && (k === 0 || x === (n[k - 1] ?? NaN) + 1));
}

/** The first cells of the rows right under `row`, up to the first one empty at `col`. */
function under(s: Scope, row: number, col: number): CellModel[] {
  const out: CellModel[] = [];
  for (let r = row + 1; r <= row + LOOKED_AT; r++) {
    const first = s.cells(r)[0];
    if (first === undefined || first.at.col !== col) break;
    out.push(first);
  }
  return out;
}

/** Whether numbers beside a word are no values of a list: five or more, or unlike the cells right under them. */
function unlikeValues(s: Scope, row: number, numbers: readonly CellModel[]): boolean {
  const styles = s.grid.styles;
  const below = s.cells(row + 1);
  const pairs = numbers.flatMap((c) => below.filter((b) => b.at.col === c.at.col).map((b) => [c, b] as const));
  return (
    numbers.length >= NUMBERS_ENOUGH ||
    pairs.every(([, b]) => typingKind(b, styles) === "text") ||
    pairs.every(([c, b]) => apart(styles, c) !== "" && apart(styles, c) !== apart(styles, b))
  );
}

/** Whether the row's `cells` head a table by numbers that count up. */
export function numberedRow(s: Scope, row: number, cells: readonly CellModel[]): boolean {
  const numbers = cells.filter((c) => whole(s, c) !== null);
  const [first] = numbers;
  if (first === undefined || numbers.length < NUMBERS || !counts(s, numbers)) return false;
  if (numbers.some((c, k) => c.at.col !== first.at.col + k)) return false;
  s.grid.counting.add(row);
  if (!cells.every((c) => numbers.includes(c) || isHeading(c, s.grid.styles))) return false;
  const empty = cells[0] === first;
  if (!empty && !unlikeValues(s, row, numbers)) return false;
  const corner = empty ? first.at.col - 1 : (cells[0]?.at.col ?? 0);
  const labels = under(s, row, corner);
  return labels.length >= LABELED_ROWS && (labels.every((c) => textOf(c) !== null) || counts(s, labels));
}
