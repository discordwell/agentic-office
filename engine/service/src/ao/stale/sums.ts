// A table's total that was the sum of the rows above it and no longer is, once a save changed one side and not the
// other: certain, since the file itself added up before. A total is a row whose label says so; what it adds are the
// figures of its column right above it, as many as gave it before, less rows the save took out and with those it put in.
import { digitsLike, figuresIn, thousandsIn } from "./figures.ts";
import type { Place } from "./places.ts";

export interface Unsummed {
  readonly place: Place;
  readonly column: number;
  /** The figure the total shows, and what its rows add up to now in the same form. */
  readonly shows: string;
  readonly adds: string;
  readonly rows: readonly [first: Place, last: Place];
  /** The total and each figure above it that is another now, as they are shown; none where no figure is. */
  readonly figures: readonly string[];
}

const TOTAL =
  /(?<!\p{L})(?:sub-?total|total|totals|totale|totaal|totalt|in all|overall|altogether|sum|summe|summa|suma|somme|som|gesamt\p{L}*|insgesamt|zwischensumme|samlet|samtals|i alt|razem|łącznie|ogółem|(?:amount|balance|total) due|(?:left )?to pay|payable|zu zahlen|zahlbetrag|à payer|a pagar|da pagare|te betalen|att betala|at betale|å betale|do zapłaty|netto|brutto|net|gross)(?!\p{L})/iu;
const labelIn = (r: Place): string => (r.cells ?? []).find((c) => /\p{L}/u.test(c)) ?? "";

/** The one figure a cell shows, as a number; null for a cell with none, with several or with words beside it. */
function amount(cell: string | undefined): number | null {
  if (cell === undefined || !/^[^\p{L}]*\d[^\p{L}]*(?:\p{L}{1,4}\.?)?$/u.test(cell.trim())) return null;
  const [f, ...more] = figuresIn(cell);
  if (f === undefined || more.length > 0 || f.unit === "%") return null;
  const negative = /^\s*[-−–(]/u.test(cell);
  return (negative ? -1 : 1) * Number(f.n);
}

const cents = (n: number): number => Math.round(n * 100);

/** The head of a column of shares of a whole. */
const SHARES = /%|(?<!\p{L})(?:per ?cent|percentage|prosent|procent|prozent|share|andel|anteil|part|aandeel|quota|udział)(?!\p{L})/iu;

/**
 * Whether shares that make 100 miss it only by their rounding: each may be half its last digit out, and Word files and
 * workbooks alike print such a table as it is.
 */
function roundedShares(head: string, shown: number, sum: number, cells: readonly string[]): boolean {
  if (Math.abs(shown) !== 100 || !SHARES.test(head)) return false;
  const digits = Math.max(...cells.map((c) => /[.,](\d+)\D*$/u.exec(c.trim())?.[1]?.length ?? 0));
  return Math.abs(sum - shown) <= cells.length * 0.5 * 10 ** -digits + 1e-9;
}

interface Sum {
  readonly total: Place;
  readonly column: number;
  readonly ids: readonly string[];
}

const rowsOf = (places: readonly Place[]): Map<string, Place[]> => {
  const by = new Map<string, Place[]>();
  for (const p of places)
    if (p.cells !== undefined && p.table !== undefined) {
      const rows = by.get(p.table);
      if (rows === undefined) by.set(p.table, [p]);
      else rows.push(p);
    }
  return by;
};

/** Each total of the table's rows that is the sum of the figures right above it: of the most rows that give it, two at least. */
function sumsIn(rows: readonly Place[]): Sum[] {
  return rows.flatMap((total, r): Sum[] => {
    if (!TOTAL.test(labelIn(total))) return [];
    return (total.cells ?? []).flatMap((cell, column): Sum[] => {
      const shown = amount(cell);
      if (shown === null || total.formulas?.has(column) === true) return [];
      let [sum, count] = [0, 0];
      let best: number | null = null;
      for (let k = r - 1; k >= 0; k--) {
        const n = amount(rows[k]?.cells?.[column]);
        if (n === null) {
          if ((rows[k]?.cells?.[column] ?? "").trim() === "") continue;
          break;
        }
        sum += n;
        count++;
        if (count > 1 && cents(sum) === cents(shown)) best = k;
      }
      return best === null ? [] : [{ total, column, ids: rows.slice(best, r).map((x) => x.id) }];
    });
  });
}

/** Where one cell of a row is. */
export const atCell = (p: Place, column: number): string => p.ats?.[column] ?? p.at;

/** Each total of a table that gave its sum before and does not now, by its place now. */
export function unsummedIn(before: readonly Place[], after: readonly Place[]): Unsummed[] {
  const now = rowsOf(after);
  const by = thousandsIn(before);
  return [...rowsOf(before)].flatMap(([table, was]) => {
    const is = now.get(table);
    if (is === undefined || is.map((r) => r.text).join("\n") === was.map((r) => r.text).join("\n")) return [];
    return sumsIn(was).flatMap((s): Unsummed[] => {
      const at = is.findIndex((r) => r.id === s.total.id);
      const had = new Map(was.map((r) => [r.id, r]));
      // The rows that gave it, and those put in among them. A row put in over the first of them is one of them only
      // where no row of figures stands over it: a line put in over "Net" is one more that Net adds, not "To pay".
      const first = is.findIndex((r) => s.ids.includes(r.id));
      if (at < 0 || first < 0 || first >= at) return [];
      const above = is.slice(0, first).findLastIndex((r) => had.has(r.id));
      const top = amount(is[above]?.cells?.[s.column]) === null ? above + 1 : first;
      const rows = is.slice(top, at).filter((r) => amount(r.cells?.[s.column]) !== null);
      const unread = is
        .slice(top, at)
        .some((r) => (r.cells?.[s.column] ?? "").trim() !== "" && amount(r.cells?.[s.column]) === null);
      const [cell, place] = [is[at]?.cells?.[s.column], is[at]];
      const shown = amount(cell);
      const [head, last] = [rows[0], rows.at(-1)];
      if (shown === null || cell === undefined || place === undefined || head === undefined || last === undefined || unread)
        return [];
      const sum = rows.reduce((t, r) => t + (amount(r.cells?.[s.column]) ?? 0), 0);
      const figures = rows.map((r) => r.cells?.[s.column] ?? "");
      if (cents(sum) === cents(shown) || roundedShares(is[0]?.cells?.[s.column] ?? "", shown, sum, figures)) return [];
      const anew = rows.filter((r) => had.get(r.id)?.cells?.[s.column] !== r.cells?.[s.column]).map((r) => r.cells?.[s.column] ?? "");
      const isNew = anew.length > 0 || s.total.cells?.[s.column] !== cell;
      return [
        {
          ...{ place, column: s.column, shows: cell.trim(), rows: [head, last] },
          adds: digitsLike(String(cents(Math.abs(sum)) / 100), cell.trim(), by()),
          figures: isNew ? [cell, ...anew] : [],
        },
      ];
    });
  });
}
