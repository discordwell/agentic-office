// A table that shares out a figure, how the money of a round is spent, and still adds up to the old one once a save
// changed that figure where the text gives it. The table names no total, or one that its rows add up to still, as where
// the costs rose and who pays them did not, so nothing in it is wrong by itself. Certain
// enough where the save changed the figure in two places or the table gives each row's share of a hundred, and none of
// its own figures.
import type { Change } from "./changed.ts";
import { figuresIn, thousandsIn } from "./figures.ts";
import type { Place } from "./places.ts";
import { amount, amountLike, cents, LIST, rowsOf } from "./sums.ts";

export interface Unshared {
  /** The first and the last row that share it out, and their column. */
  readonly rows: readonly [first: Place, last: Place];
  readonly column: number;
  /** What the rows add up to in their own form, and the figure as it is now with where it stands. */
  readonly adds: string;
  readonly now: string;
  readonly places: readonly Place[];
}

/** Fewer rows, or a smaller figure, make another by chance; a total under them is a row too. */
const ROWS = 3;
const LEAST = 100;

interface Column {
  readonly column: number;
  readonly rows: readonly Place[];
  readonly sum: number;
  readonly unit: string | null;
  /** Whether a last row gives the sum. */
  readonly totalled: boolean;
}

/** A share of a hundred, "45%"; null for any other cell. */
const share = (cell: string | undefined): number | null => {
  const [, n] = /^(\d+(?:[.,]\d+)?)\s?%$/u.exec(cell?.trim() ?? "") ?? [];
  return n === undefined ? null : Number(n.replace(",", "."));
};

/** A column whose cells are figures of one unit, all but a heading over them; none where another holds words or nothing. */
function columnOf(rows: readonly Place[], column: number): Column[] {
  const read = (r: Place): number | null => share(r.cells?.[column]) ?? amount(r.cells?.[column]);
  const own = rows[0] !== undefined && read(rows[0]) === null ? rows.slice(1) : rows;
  const all = own.flatMap((r) => read(r) ?? []);
  const [unit = null, ...units] = new Set(own.map((r) => figuresIn(r.cells?.[column] ?? "")[0]?.unit ?? null));
  if (own.length < ROWS || own.length > LIST || all.length < own.length || units.length > 0 || own.some((r) => r.formulas?.has(column) === true)) return [];
  const [shared, total] = [all.slice(0, -1), all.at(-1)];
  const under = shared.reduce((n, x) => n + x, 0);
  if (total !== undefined && cents(under) === cents(total)) return [{ column, rows: own.slice(0, -1), sum: under, unit, totalled: true }];
  return [{ column, rows: own, sum: all.reduce((n, x) => n + x, 0), unit, totalled: false }];
}

/** The tables that share out the old value of a figure the save changed, `rows` those of the file before and after it. */
export function unsharedIn(before: readonly Place[], after: readonly Place[], changes: readonly Change[]): Unshared[] {
  const figures = changes.flatMap(({ was, now, pairs }) => (was.k === "figure" && now.k === "figure" && was.unit !== null && was.unit !== "%" && was.unit === now.unit && Number(was.n) >= LEAST ? [{ was, now, pairs }] : []));
  if (figures.length === 0) return [];
  const textOf = (rows: readonly Place[]): string => rows.map((r) => r.text).join("\n");
  // By its words, as a slide that was put in moves each table after it.
  const olds = new Set([...rowsOf(before).values()].map(textOf));
  const by = thousandsIn(before);
  const columnsOf = (rows: readonly Place[]): Column[] => Array.from({ length: Math.max(...rows.map((r) => r.cells?.length ?? 0)) }, (_, k) => k).flatMap((column) => columnOf(rows, column));
  const totals = (places: readonly Place[]): string[] => [...rowsOf(places).values()].flatMap(columnsOf).flatMap((c) => (c.totalled ? [`${c.unit} ${cents(c.sum)}`] : []));
  const [had, has] = [totals(before), new Set(totals(after))];
  /** Whether another table's rows and total went with the figure, as the costs do that somebody pays. */
  const isFollowed = ({ was, now }: (typeof figures)[number]): boolean => had.filter((t) => t === `${was.unit} ${cents(Number(was.n))}`).length > 1 && has.has(`${now.unit} ${cents(Number(now.n))}`);
  return [...rowsOf(after).values()].flatMap((rows): Unshared[] => {
    if (!olds.has(textOf(rows))) return [];
    const read = columnsOf(rows);
    const isShared = read.some((of) => of.unit === "%" && cents(of.sum) === cents(100));
    return read.flatMap((of): Unshared[] => {
      const change = figures.find((f) => f.was.unit === of.unit && cents(Number(f.was.n)) === cents(of.sum) && (isShared || f.pairs.length > 1 || isFollowed(f)));
      const [first, last] = [of.rows[0], of.rows.at(-1)];
      if (change === undefined || first === undefined || last === undefined) return [];
      return [{ rows: [first, last], column: of.column, adds: amountLike(of.sum, first.cells?.[of.column] ?? "", by()), now: change.now.text, places: change.pairs.map((p) => p.after) }];
    });
  });
}
