// A row that was one row above it less another, "Left over" under "Money in" and "Money out", or the two together, and no
// longer is: certain, since the file worked out before. The two are the rows of figures right above it, or two rows that
// add up others, and the figures of the row have to be too long to come so by chance.
import { type Place } from "./places.ts";
import { thousandsIn } from "./figures.ts";
import { amount, amountLike, cents, digitsIn, labelIn, LIST, LONG, rowsOf, sumsIn } from "./sums.ts";

export interface Unleft {
  readonly place: Place;
  readonly column: number;
  /** The figure the row shows, the two it is made of as they are now, and what they make in its form. */
  readonly shows: string;
  readonly of: readonly [string, string];
  readonly by: "less" | "and";
  readonly makes: string;
  readonly rows: readonly [Place, Place];
  /** The figure and each of the two that is another now: no fault where they were given so. */
  readonly figures: readonly string[];
}

interface Less {
  readonly row: number;
  readonly of: readonly [number, number];
  readonly by: Unleft["by"];
  readonly columns: readonly number[];
}

const make = (a: number, b: number, by: Unleft["by"]): number => (by === "less" ? a - b : a + b);

/** The rows of a table that are two others' difference or sum in every column where they show a figure. */
function lessIn(rows: readonly Place[]): Less[] {
  if (rows.length > LIST) return [];
  const figures = rows.map((r) => (r.cells ?? []).map((c, k) => (r.formulas?.has(k) === true ? null : amount(c))));
  const read = rows.map((r) => (r.cells ?? []).map(amount));
  const totals = [...new Set(sumsIn(rows).map((s) => rows.indexOf(s.total)))];
  return rows.flatMap((_, row): Less[] => {
    const shown = (figures[row] ?? []).flatMap((n, column) => (n === null || n === 0 ? [] : [{ n, column }]));
    const digits = [...new Set(shown.map((s) => s.n))].reduce((n, x) => n + digitsIn(x), 0);
    if (digits < LONG || totals.includes(row)) return [];
    const over = read.flatMap((r, k) => (k < row && labelIn(rows[k] as Place) !== "" && shown.every((s) => (r[s.column] ?? null) !== null) ? [k] : []));
    const near = over.slice(-2);
    const sums = over.filter((k) => totals.includes(k));
    const pairs = [near, ...sums.flatMap((a, i) => sums.slice(i + 1).map((b) => [a, b]))];
    for (const [a, b] of pairs)
      for (const by of ["less", "and"] as const)
        if (a !== undefined && b !== undefined && shown.every(({ n, column }) => cents(make(read[a]?.[column] ?? 0, read[b]?.[column] ?? 0, by)) === cents(n)))
          return [{ row, of: [a, b], by, columns: shown.map((s) => s.column) }];
    return [];
  });
}

/** One of a figure's last digit, by which rounded figures miss what they make; none for one to the penny. */
const roundOf = (cell: string): number => (/[.,]\d\d\D*$/u.test(cell) ? 0 : /[.,]\d\D*$/u.test(cell) ? 0.1 : 1);

/** Whether the rows with a figure in the column, from the first of the two to the row they make, are the ones they were. */
function sameBetween(was: readonly Place[], now: readonly Place[], column: number, first: string, last: string): boolean {
  const between = (rows: readonly Place[]): string => {
    const ids = rows.map((r) => r.id);
    return rows.slice(ids.indexOf(first), ids.indexOf(last) + 1).flatMap((r) => (amount(r.cells?.[column]) === null ? [] : [r.id])).join(" ");
  };
  return between(was) === between(now);
}

/** Each such row that no longer is what the two make, by its place now. */
export function unleftIn(before: readonly Place[], after: readonly Place[]): Unleft[] {
  const now = rowsOf(after);
  const by = thousandsIn(before);
  return [...rowsOf(before)].flatMap(([table, was]) => {
    const rows = now.get(table) ?? [];
    const is = new Map(rows.map((r) => [r.id, r]));
    const had = new Set(was.map((r) => r.id));
    if (is.size === 0 || was.every((r) => is.get(r.id)?.text === r.text)) return [];
    return lessIn(was).flatMap((l): Unleft[] => {
      const [place, a, b] = [l.row, ...l.of].map((k) => is.get(was[k]?.id ?? ""));
      if (place === undefined || a === undefined || b === undefined) return [];
      return l.columns.flatMap((column): Unleft[] => {
        const cells = [place, a, b].map((r) => (r.cells?.[column] ?? "").trim());
        const [shows = "", x = "", y = ""] = cells;
        const [n, p, q] = cells.map(amount);
        if (n == null || p == null || q == null || place.formulas?.has(column) === true) return [];
        // A row put in between takes its part in it, as a loan paid off does in what is left over.
        if (!sameBetween(was, rows, column, a.id, place.id)) return [];
        const makes = make(p, q, l.by);
        // And so does a new one right above the two, as what was brought forward.
        const above = rows.slice(0, rows.indexOf(a)).filter((r) => !had.has(r.id)).reduce((sum, r) => sum + (amount(r.cells?.[column]) ?? 0), 0);
        if (above !== 0 && cents(makes + above) === cents(n)) return [];
        const old = [l.row, ...l.of].map((k) => (was[k]?.cells?.[column] ?? "").trim());
        // Three figures given anew may each have been rounded before they were written.
        const least = cells.every((c, i) => c !== old[i]) ? 1 : 0;
        if (Math.abs(cents(makes) - cents(n)) <= Math.max(least, cents(roundOf(shows)))) return [];
        return [{ place, column, shows, of: [x, y], by: l.by, makes: amountLike(makes, shows, by()), rows: [a, b], figures: cells.filter((c, i) => c !== old[i]) }];
      });
    });
  });
}
