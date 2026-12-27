// What every row of a table kept between its columns, an amount at its number times its price, a week at three times
// the day, a price with its tax, once a change of the one left some rows without it. Certain where all of them kept it:
// silent on a table with one row that did not, on a figure that was itself set to another, and where all have another
// rate now.
import { digitsLike, digitsOf, figuresIn, thousandsIn, type FigureIn } from "./figures.ts";
import type { Place } from "./places.ts";
import { otherWays } from "./kept-ways.ts";
import { figureOf } from "./products.ts";

export interface Unkept {
  /** The rows that have it no longer, as they are now, and how many had it. */
  readonly rows: readonly Place[];
  readonly had: number;
  /** The column that follows from others, by its heading, and what makes it: `3 times "Day"`, `"Number" times "Each"`. */
  readonly made: string;
  readonly by: string;
  /** Whether two columns make it, and each row still shows the figure it had before one of them changed. */
  readonly isAmount: boolean;
  readonly isLeft: boolean;
  /** Of the first row: "3 times 12.50", what that makes in the figure's form, and what it shows. */
  readonly now: string;
  readonly makes: string;
  readonly shows: string;
  /** Every figure of those rows that the relation is of. */
  readonly figures: readonly string[];
}

/** Rows that prove a rate, and that prove an amount, which two figures make: fewer may come to it by chance. */
const RATED = 5;
const MADE = 3;
/** Digits of a figure that others make by chance. */
const SMALL = 2;
/** Columns of figures past which a table is a grid of measurements. */
export const COLUMNS = 12;
/** A week at 3 days' price or a crate of 12; and so many percent on or off, by halves. */
const TIMES = Array.from({ length: 11 }, (_, k) => k + 2);
const PERCENTS = Array.from({ length: 100 }, (_, k) => (k + 1) * 5);
const RATES: readonly number[] = [...TIMES, ...PERCENTS.flatMap((p) => [(1000 + p) / 1000, (1000 - p) / 1000])];

export type Row = readonly (FigureIn | null)[];
/** What a row's own figures make, and how much more or less where those of the columns `rounded` were rounded themselves. */
export type Rule = (row: Row, rounded?: (column: number) => boolean) => { readonly now: string; readonly n: number; readonly give: number } | null;

export const valueOf = (f: FigureIn): number => Number(f.n);
/** The decimals a figure shows, 2 of "25.00". */
const decimals = (f: FigureIn): number => Math.max(/[.,](\d{1,2})\D*$/u.exec(f.text)?.[1]?.length ?? 0, (/\.(\d+)$/u.exec(digitsOf(f.text))?.[1] ?? "").length);
/** Half its last digit, by which a figure may miss what it was rounded from. */
export const slack = (f: FigureIn): number => 0.5 * 10 ** -decimals(f);
export const isTelling = (f: FigureIn | null | undefined): boolean => f != null && f.text.replace(/\D/gu, "").length > SMALL;

const rated = (from: number, rate: number): Rule => (row, rounded = () => false) => {
  const a = row[from];
  return a == null ? null : { now: `${rate} times ${a.text}`, n: valueOf(a) * rate, give: rounded(from) ? slack(a) * rate : 0 };
};
const multiplied = (i: number, j: number): Rule => (row, rounded = () => false) => {
  const [a, b] = [row[i], row[j]];
  return a == null || b == null ? null : { now: `${a.text} times ${b.text}`, n: valueOf(a) * valueOf(b), give: (rounded(i) ? slack(a) * valueOf(b) : 0) + (rounded(j) ? slack(b) * valueOf(a) : 0) };
};
/** Whether the row has in `to` what its others make: to the digit, or as nearly as rounded ones do. */
export const keeps = (row: Row, rule: Rule, to: number, rounded?: (column: number) => boolean): boolean => {
  const [is, f] = [rule(row, rounded), row[to]];
  return is !== null && f != null && Math.abs(is.n - valueOf(f)) <= slack(f) + is.give + 1e-9;
};

/** Whether the row gives a figure other than none in each of these columns. */
export const isFull = (row: Row | null, columns: readonly number[]): row is Row => row !== null && columns.every((c) => row[c] != null && valueOf(row[c]) !== 0);

export interface Table {
  /** Each row's figures as they were and as they are now, null for one that went or has other columns. */
  readonly was: (row: number) => Row;
  readonly now: (row: number) => Row | null;
  readonly places: readonly (Place | null)[];
  readonly all: readonly number[];
  readonly changed: readonly number[];
  /** What a column is headed; null where nothing heads it, or another word does now. */
  readonly head: (column: number, first: number) => string | null;
}

const figuresOf = (p: Place): Row => (p.cells ?? []).map((c, k) => (p.formulas?.has(k) === true ? null : figureOf(c)));

/** The figures of each place, read once each is asked for. */
function readOnce(places: readonly (Place | null)[]): (k: number) => Row | null {
  const read = new Map<number, Row | null>();
  return (k) => {
    const place = places[k] ?? null;
    const row = read.get(k) ?? (place === null ? null : figuresOf(place));
    read.set(k, row);
    return row;
  };
}

/** The rows of `is` by their first cell, but for one that stands over several. */
function byFirst(is: readonly Place[]): Map<string, Place> {
  const all = Map.groupBy(is, (p) => p.cells?.[0] ?? "");
  return new Map([...all].flatMap(([first, [row, ...more]]) => (row === undefined || more.length > 0 || first.trim() === "" ? [] : [[first, row] as const])));
}

/** `after`: the rows as they are now, by their tables. */
function tableOf(rows: readonly Place[], now: ReadonlyMap<string, Place>, after: ReadonlyMap<string, readonly Place[]>): Table {
  // A row whose every figure is another was not known again by its words: it is by its first cell.
  const known = new Set(rows.flatMap((r) => (now.has(r.id) ? [r.id] : [])));
  const table = rows.flatMap((r) => now.get(r.id)?.table ?? [])[0];
  const [firsts, others] = [byFirst(rows), byFirst(table === undefined || known.size === rows.length ? [] : (after.get(table) ?? []))];
  const places = rows.map((r) => {
    const first = r.cells?.[0] ?? "";
    const other = firsts.get(first) === r ? others.get(first) : undefined;
    const is = now.get(r.id) ?? (other === undefined || known.has(other.id) ? undefined : other);
    return is?.cells?.length === r.cells?.length ? (is ?? null) : null;
  });
  const [had, has] = [readOnce(rows), readOnce(places)];
  const all = rows.map((_, k) => k);
  return {
    was: (k) => had(k) ?? [],
    now: has,
    places,
    all,
    changed: all.filter((k) => places[k] !== null && places[k]?.text !== rows[k]?.text),
    head: (column, first) => {
      for (let k = first - 1; k >= 0; k--) {
        const text = rows[k]?.cells?.[column]?.trim() ?? "";
        // "Age in 2031", "Out of 40" head a column too, at the table's head.
        if (/\p{L}/u.test(text) && (k === 0 || figuresIn(text).length === 0)) return places[k]?.cells?.[column]?.trim() === text ? text : null;
      }
      return null;
    },
  };
}

/** The rows of a table that give figures in these columns, where enough of them prove a rule: no two by the same ones, and each by one that is no small one. */
function provedBy({ was, all }: Table, columns: readonly number[], to: number, least: number): number[] {
  const full = all.filter((k) => isFull(was(k), columns));
  const told = full.filter((k) => isTelling(was(k)[to])).map((k) => columns.map((c) => was(k)[c]?.n).join(" "));
  return new Set(told).size >= least ? full : [];
}

/** The rates at which each of these rows has the column `to` of the column `from`. */
function ratesOf(rows: readonly Row[], from: number, to: number, rates: readonly number[] = RATES): readonly number[] {
  let left = rates;
  for (const row of rows) {
    if (left.length === 0) return left;
    if (isFull(row, [from, to])) left = left.filter((rate) => keeps(row, rated(from, rate), to));
  }
  return left;
}

/** Whether these rows, three or more, all have the column `to` at one rate of the column `from`, whatever it is, as far as rounded figures tell. */
function atOneRate(rows: readonly (Row | null)[], from: number, to: number): boolean {
  const rates = rows.flatMap((row) => {
    if (!isFull(row, [from, to])) return [];
    const [a, c] = [row[from], row[to]];
    return a == null || c == null ? [] : [[(valueOf(c) - slack(c)) / (valueOf(a) + slack(a)), (valueOf(c) + slack(c)) / (valueOf(a) - slack(a))] as const];
  });
  return rates.length >= MADE && Math.max(...rates.map(([least]) => least)) <= Math.min(...rates.map(([, most]) => most));
}

export function unkept(table: Table, rule: Rule, of: readonly number[], to: number, had: readonly number[], by: (heads: readonly string[]) => string, thousands: () => string): Unkept[] {
  const [made, ...heads] = [to, ...of].map((c) => table.head(c, had[0] ?? 0));
  if (made == null || heads.some((h) => h === null)) return [];
  const isSame = (k: number, c: number): boolean => table.now(k)?.[c]?.n === table.was(k)[c]?.n;
  const lost = table.changed.filter((k) => {
    const now = table.now(k);
    return isFull(table.was(k), [...of, to]) && now?.[to] != null && rule(now) !== null && of.some((c) => !isSame(k, c)) && !keeps(now, rule, to, (c) => !isSame(k, c));
  });
  const [first] = lost;
  const [from, ...more] = of;
  // Rows that were given a rate of their own.
  if (from !== undefined && more.length === 0 && lost.some((k) => !isSame(k, to)) && atOneRate(lost.map(table.now), from, to)) return [];
  const [is, shown] = first === undefined ? [null, null] : [rule(table.now(first) ?? []), table.now(first)?.[to]];
  if (is === null || shown == null) return [];
  return [
    {
      rows: lost.flatMap((k) => table.places[k] ?? []),
      had: had.length,
      made,
      by: by(heads.map((h) => `"${h ?? ""}"`)),
      isAmount: of.length > 1,
      isLeft: lost.every((k) => isSame(k, to)),
      now: is.now,
      makes: digitsLike(String(Number(is.n.toFixed(decimals(shown)))), shown.text, thousands()),
      shows: shown.text,
      figures: lost.flatMap((k) => [...of, to].flatMap((c) => table.now(k)?.[c]?.text ?? [])),
    },
  ];
}

/** Each relation that every row of a table kept before the change and some do not now. */
export function unkeptIn(before: readonly Place[], after: readonly Place[]): Unkept[] {
  const now = new Map(after.map((p) => [p.id, p]));
  const thousands = thousandsIn(before);
  const tables = Map.groupBy(after.filter((p) => p.table !== undefined), (p) => p.table ?? "");
  return [...Map.groupBy(before.filter((p) => p.cells !== undefined), (p) => p.table ?? "").values()].flatMap((rows): Unkept[] => {
    const table = tableOf(rows, now, tables);
    // The rows that changed are asked first: most tables keep no such relation, and a large one is not read for it.
    const changed = table.changed.map(table.was);
    const columns = [...new Set(changed.flatMap((r) => r.flatMap((f, c) => (f === null || f.unit === "%" ? [] : [c]))))].toSorted((a, b) => a - b);
    if (columns.length > COLUMNS) return [];
    const found = columns.flatMap((to): Unkept[] => {
      const others = columns.filter((c) => c !== to);
      const amounts = others.flatMap((i, n) =>
        others.slice(n + 1).flatMap((j): Unkept[] => {
          const [of, rule] = [[i, j], multiplied(i, j)];
          if (!changed.every((r) => !isFull(r, [i, j, to]) || keeps(r, rule, to))) return [];
          const had = provedBy(table, [i, j, to], to, MADE);
          return had.length > 0 && had.every((k) => keeps(table.was(k), rule, to)) ? unkept(table, rule, of, to, had, ([a = "", b = ""]) => `${a} times ${b}`, thousands) : [];
        }),
      );
      if (amounts.length > 0) return amounts.slice(0, 1);
      return others.flatMap((from): Unkept[] => {
        const near = ratesOf(changed, from, to);
        const had = near.length === 0 ? [] : provedBy(table, [from, to], to, RATED);
        const [rate, ...more] = had.length === 0 ? [] : ratesOf(had.map(table.was), from, to, near);
        if (rate === undefined || more.length > 0 || atOneRate(table.all.map(table.now), from, to)) return [];
        // Where most rows have the same figure in both, a rate such as 0.995 is what one that differs rounds to.
        const same = had.filter((k) => table.was(k)[from]?.n === table.was(k)[to]?.n);
        if (same.length * 2 > had.length) return [];
        const lost = unkept(table, rated(from, rate), [from], to, had, ([a = ""]) => `${String(rate)} times ${a}`, thousands);
        // A price with its tax that was itself set to another, as at a lower rate, leaves the price before it as it is.
        return to < from && rate < 1 ? lost.filter((u) => !u.isLeft) : lost;
      });
    });
    // One fault of a row is said by the first relation that it breaks.
    const said = new Set(found.flatMap((u) => u.rows.map((r) => r.id)));
    return [...found, ...otherWays(table, thousands).filter((u) => !u.rows.some((r) => said.has(r.id)))];
  });
}
