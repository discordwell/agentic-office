// A table's total that was the sum of the rows above it and no longer is, once a save changed one side and not the
// other: certain, since the file itself added up before. A total is a row whose label says so, or one that its figures
// prove to be one, as "Money out" under what was spent; what it adds are the figures of its column right above it, as
// many as gave it before, less rows the save took out and with those it put in.
import { digitsLike, figuresIn, thousandsIn } from "./figures.ts";
import type { Place } from "./places.ts";

export interface Unsummed {
  readonly place: Place;
  readonly column: number;
  /** The figure the total shows, and what its rows add up to now in the same form. */
  readonly shows: string;
  readonly adds: string;
  readonly rows: readonly [first: Place, last: Place];
  /** Whether rows of figures stand over the first of them, which it does not add. */
  readonly isPart: boolean;
  /** The total and each figure above it that is another now, as they are shown; none where no figure is. */
  readonly figures: readonly string[];
}

const TOTAL =
  /(?<!\p{L})(?:sub-?total|total|totals|totale|totaal|totalt|in all|overall|altogether|sum|summe|summa|suma|somme|som|gesamt\p{L}*|insgesamt|zwischensumme|samlet|samtals|i alt|razem|łącznie|ogółem|(?:amount|balance|total) due|(?:left )?to pay|payable|zu zahlen|zahlbetrag|à payer|a pagar|da pagare|te betalen|att betala|at betale|å betale|do zapłaty|netto|brutto|net|gross)(?!\p{L})/iu;
export const labelIn = (r: Place): string => (r.cells ?? []).find((c) => /\p{L}/u.test(c)) ?? "";

/** A row whose amount comes off the others, and may stand there without a minus: "Discount, 10 %", "Less grant from the town". */
export const OFF: RegExp =
  /(?<!\p{L})(?:less|minus|discount|rebate|refund|deposit|grant|paid|credit|rabatt|skonto|abzüglich|anzahlung|remise|acompte|korting|sconto|descuento|avdrag|fradrag|rabat)(?!\p{L})/iu;

/** Whether a label is a total's word alone, "Total" or "Grand total (£)", and not a rate as "Overhead, % of total cost". */
const isTotalAlone = (label: string): boolean =>
  TOTAL.test(label) && !/\p{L}/u.test(label.replace(TOTAL, "").replace(/(?<!\p{L})grand(?!\p{L})/iu, ""));

/** The one figure a cell shows, as a number; null for a cell with none, with several or with words beside it. */
export function amount(cell: string | undefined): number | null {
  if (cell === undefined || !/^[^\p{L}]*\d[^\p{L}]*(?:\p{L}{1,4}\.?)?$/u.test(cell.trim())) return null;
  const [f, ...more] = figuresIn(cell);
  if (f === undefined || more.length > 0 || f.unit === "%") return null;
  const negative = /^\s*[-−–(]/u.test(cell);
  return (negative ? -1 : 1) * Number(f.n);
}

/** An amount as the cell `like` writes one, with its sign: "-£20" or "(20)" for one below nought. */
export function amountLike(n: number, like: string, by: string): string {
  const [, open = "", bare = ""] = /^\s*([-−–(]?)(.*?)\)?\s*$/u.exec(like) ?? [];
  const text = digitsLike(String(cents(Math.abs(n)) / 100), bare, by);
  if (n >= 0) return text;
  return open === "(" ? `(${text})` : `${open === "" ? "-" : open}${text}`;
}

export const cents = (n: number): number => Math.round(n * 100);

/** The digits a cell shows behind its point: none in "1,234", whose comma parts the thousands. */
const decimalsOf = (cell: string): number => (/[1-9]\d*,\d{3}\D*$/u.test(cell) ? 0 : (/[.,](\d+)\D*$/u.exec(cell)?.[1]?.length ?? 0));
/** Whether figures miss what they make by no more than their rounding: each may be half its last digit out. */
const isWithin = (miss: number, cells: readonly string[]): boolean => Math.abs(miss) <= cells.length * 0.5 * 10 ** -Math.max(...cells.map(decimalsOf)) + 1e-9;

/** The head of a column of shares of a whole. */
const SHARES = /%|(?<!\p{L})(?:per ?cent|percentage|prosent|procent|prozent|share|andel|anteil|part|aandeel|quota|udział)(?!\p{L})/iu;

/**
 * Whether shares that make 100 miss it only by their rounding: each may be half its last digit out, and Word files and
 * workbooks alike print such a table as it is.
 */
function roundedShares(head: string, shown: number, sum: number, cells: readonly string[]): boolean {
  if (Math.abs(shown) !== 100 || !SHARES.test(head)) return false;
  return isWithin(sum - shown, cells);
}

/** The head of a column whose last row is no sum: "Average of dues". */
const NO_SUM = /(?<!\p{L})(?:average|avg|mean|median|min|max|minimum|maximum|durchschnitt|mittelwert|moyenne|media|promedio|gemiddelde|średnia|snitt)(?!\p{L})/iu;
const isNoSum = (rows: readonly Place[], column: number): boolean => rows.some((r) => NO_SUM.test(r.cells?.[column] ?? ""));

export interface Sum {
  readonly total: Place;
  readonly column: number;
  readonly ids: readonly string[];
}

export const rowsOf = (places: readonly Place[]): Map<string, Place[]> => {
  const by = new Map<string, Place[]>();
  for (const p of places)
    if (p.cells !== undefined && p.table !== undefined) {
      const rows = by.get(p.table);
      if (rows === undefined) by.set(p.table, [p]);
      else rows.push(p);
    }
  return by;
};

/** Digits of a sum in one column or in two that no figures come to by chance, and the rows that a sum in one alone adds. */
export const LONG = 5;
const MANY = 3;
/** Rows of a table past which it is a list, where figures enough come to some other by chance. */
export const LIST = 300;
export const digitsIn = (n: number): number => String(Math.abs(cents(n))).replace(/0+$/u, "").length;

interface Column {
  readonly shown: number;
  readonly sum: number;
  readonly count: number;
}
/** Whether these columns of one row prove that it adds the rows above: two of other figures, or one of many rows. */
function isProof(even: readonly Column[]): boolean {
  const own = [...new Map(even.map((of) => [of.shown, of])).values()];
  return own.reduce((n, of) => n + digitsIn(of.shown), 0) >= LONG && (own.length > 1 || own.some((of) => of.count >= MANY));
}

/** Rows among those of a total that it does not add: a part of the row above, or what is told beside them. */
const APART = /^\P{L}*(?:of which|of (?:these|them)|thereof|including|incl\.?|average|mean|median|davon|darunter|hvorav|dont|di cui|waarvan|varav|heraf|herav|w tym)(?!\p{L})|(?<!\p{L})(?:optional|not (?:included|counted|in the total))(?!\p{L})/iu;
/** Whether a row's label says that no total adds it: a subtotal, "of which hull paint", "Rail (optional)". */
export const isApart = (label: string): boolean => TOTAL.test(label) || APART.test(label);

/** The figures of a table's rows, each read once: null for words, 0 for an empty cell. */
const figuresOf = (rows: readonly Place[]): (number | null)[][] =>
  rows.length > LIST ? [] : rows.map((r) => (r.cells ?? []).map((c) => (c.trim() === "" ? 0 : amount(c))));

/** The columns of a row with no total's label that are the sums of the same rows right above it, by the figures alone. */
function provenIn(rows: readonly Place[], figures: readonly (readonly (number | null)[])[], r: number): Sum[] {
  const total = rows[r];
  if (total === undefined) return [];
  const open = new Map(
    (figures[r] ?? []).flatMap((shown, column): [number, Column][] =>
      shown === null || shown === 0 || total.formulas?.has(column) === true ? [] : [[column, { shown, sum: 0, count: 0 }]],
    ),
  );
  for (let k = r - 1; k >= 0 && open.size > 0; k--) {
    for (const [column, of] of open) {
      const n = figures[k]?.[column] ?? 0;
      if (figures[k]?.[column] === null) open.delete(column);
      else if (n !== 0) open.set(column, { ...of, sum: of.sum + n, count: of.count + 1 });
    }
    const even = [...open].filter(([, of]) => of.count > 1 && cents(of.sum) === cents(of.shown));
    if (isProof(even.map(([, of]) => of)))
      return even.map(([column]) => ({ total, column, ids: rows.slice(k, r).map((x) => x.id) }));
  }
  return [];
}

/** Each total of the table's rows that is the sum of the figures right above it: of the most rows that give it, two at least. */
export function sumsIn(rows: readonly Place[]): Sum[] {
  const figures = figuresOf(rows);
  return rows.flatMap((total, r): Sum[] => {
    if (!TOTAL.test(labelIn(total))) return provenIn(rows, figures, r);
    return (total.cells ?? []).flatMap((cell, column): Sum[] => {
      const shown = amount(cell);
      if (shown === null || total.formulas?.has(column) === true) return [];
      // That rows of noughts come to nought proves no sum, so there the label has to say it.
      let isProven = isTotalAlone(labelIn(total));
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
        isProven ||= n !== 0;
        if (count > 1 && cents(sum) === cents(shown) && isProven) best = k;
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
      const all = is.slice(top, at).filter((r) => amount(r.cells?.[s.column]) !== null);
      const rows = all.filter((r) => had.has(r.id) || !isApart(labelIn(r)));
      const unread = is
        .slice(top, at)
        .some((r) => (r.cells?.[s.column] ?? "").trim() !== "" && amount(r.cells?.[s.column]) === null);
      const [cell, place] = [is[at]?.cells?.[s.column], is[at]];
      const shown = amount(cell);
      const [head, last] = [rows[0], rows.at(-1)];
      if (shown === null || cell === undefined || place === undefined || head === undefined || last === undefined || unread)
        return [];
      // "Average a year" in the total's place is no sum any more.
      if (TOTAL.test(labelIn(s.total)) && !TOTAL.test(labelIn(place))) return [];
      const sumOf = (some: readonly Place[]): number => some.reduce((t, r) => t + (amount(r.cells?.[s.column]) ?? 0), 0);
      const sum = sumOf(rows);
      const figures = rows.map((r) => r.cells?.[s.column] ?? "");
      const off = rows.reduce((t, r) => t + (OFF.test(labelIn(r)) ? Math.max(0, amount(r.cells?.[s.column]) ?? 0) : 0), 0);
      if ([sum, sumOf(all), sum - 2 * off].some((x) => cents(x) === cents(shown)) || roundedShares(is[0]?.cells?.[s.column] ?? "", shown, sum, figures)) return [];
      if (isNoSum(is.slice(0, top), s.column) && !isNoSum(was, s.column)) return [];
      const anew = rows.filter((r) => had.get(r.id)?.cells?.[s.column] !== r.cells?.[s.column]).map((r) => r.cells?.[s.column] ?? "");
      const isNew = anew.length > 0 || s.total.cells?.[s.column] !== cell;
      // Figures that were all given anew may have been rounded before they were written, as cells round what they show.
      const isGiven = anew.length === rows.length && s.total.cells?.[s.column] !== cell && figures.some((f) => decimalsOf(f) > 0);
      if ((isGiven || [place, ...rows].some((r) => r.rounded?.has(s.column) === true)) && isWithin(sum - shown, [cell, ...figures])) return [];
      return [
        {
          ...{ place, column: s.column, shows: cell.trim(), rows: [head, last] },
          adds: amountLike(sum, cell, by()),
          isPart: is.slice(0, top).some((r) => amount(r.cells?.[s.column]) !== null),
          figures: isNew ? [cell, ...anew] : [],
        },
      ];
    });
  });
}

/** A new row under a table's total, like those that the total adds. */
export interface Under {
  readonly total: Place;
  readonly rows: readonly Place[];
}

/** What stands under a total by right: what comes on it or off it, what it is held against, what it comes to for each, and what says of itself that it is not in it. */
const BESIDE =
  /(?<!\p{L})(?:vat|tax|mwst|ust|tva|iva|btw|moms|discount|rebate|rabatt|remise|deposit|paid|due|balance|rest|remain\p{L}*|less|plus|of which|average|mean|median|avg|schnitt|moyenne|per|each|share|option(?:al)?|no (?:answer|reply)|not (?:included|counted|in the total)|last|previous|prior|target|budget|plan|forecast|change|difference|variance|limit|minimum|maximum|min|max|note|source)(?!\p{L})/iu;

/** Rows that a change put under a total which the table ended with, and that it adds no more than before; of a workbook book-under-total.ts tells. */
export function underTotals(before: readonly Place[], after: readonly Place[]): Under[] {
  const now = rowsOf(after);
  return [...rowsOf(before)].flatMap(([table, was]): Under[] => {
    const [is, last] = [now.get(table), was.at(-1)];
    if (is === undefined || last === undefined || last.ats !== undefined || !TOTAL.test(labelIn(last))) return [];
    const at = is.findIndex((r) => r.id === last.id);
    const sums = sumsIn(was).filter((s) => s.total === last);
    const had = new Set(was.map((r) => r.id));
    const rows = at < 0 ? [] : is.slice(at + 1);
    const isLike = (r: Place): boolean =>
      !had.has(r.id) && labelIn(r) !== "" && !TOTAL.test(labelIn(r)) && !BESIDE.test(labelIn(r)) &&
      sums.every((s) => {
        const [n, most] = [amount(r.cells?.[s.column]), Math.max(...s.ids.map((id) => Math.abs(amount(was.find((w) => w.id === id)?.cells?.[s.column]) ?? 0)))];
        // One as large as the whole is held against it: another year's, or what it should come to.
        return n !== null && Math.abs(n) <= most;
      });
    return sums.length === 0 || rows.length === 0 || !rows.every(isLike) || is[at] === undefined ? [] : [{ total: is[at], rows }];
  });
}
