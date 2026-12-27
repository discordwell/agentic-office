// What the rows of a table kept one under another: a balance that goes on from the row above it, and places that go by
// points; and a year of birth beside an age, which make one year in every row. Certain where every row kept it before.
import { thousandsIn } from "./figures.ts";
import type { ColumnOff } from "./kept-columns.ts";
import type { Place } from "./places.ts";
import { figureOf } from "./products.ts";
import { amountLike } from "./sums.ts";
import { cellOf, underSaid, type Table } from "./table-columns.ts";

/** Rows from which on it is no chance that each goes on from the one above it. */
const ROWS = 3;
/** Columns of figures past which a table is a grid of measurements. */
const MOST = 8;
const amountIn = (p: Place, k: number): number | null => {
  const cell = cellOf(p, k);
  if (cell === "" || /^[-–—]$/u.test(cell)) return 0;
  const f = figureOf(cell);
  return f === null || f.unit === "%" ? null : Number(f.n) * (/^\s*[(–−-]/u.test(cell) ? -1 : 1);
};
const isTyped = (t: Table, k: number): boolean => t.body.every((p) => p.formulas?.has(k) !== true);
const near = (a: number, b: number): boolean => Math.abs(a - b) < 0.0051;

/** What a balance goes on by: the columns it adds and those it takes off. */
interface Flow {
  readonly plus: readonly number[];
  readonly less: readonly number[];
}
const flowsOf = (columns: readonly number[]): Flow[] => [
  ...columns.map((c): Flow => ({ plus: [c], less: [] })),
  ...columns.map((c): Flow => ({ plus: [], less: [c] })),
  ...columns.flatMap((a) => columns.flatMap((b): Flow[] => (a === b ? [] : [{ plus: [a], less: [b] }]))),
];
type Amounts = readonly (readonly (number | null)[])[];
const amountsOf = (t: Table): Amounts => t.body.map((p) => t.heads.map((_, k) => amountIn(p, k)));
const flowAt = (row: readonly (number | null)[], { plus, less }: Flow): number => plus.reduce((n, c) => n + (row[c] ?? Number.NaN), 0) - less.reduce((n, c) => n + (row[c] ?? Number.NaN), 0);
/** The first row, from the second on, that is not the one above with what it brings; -1 where each is. */
const brokenAt = (rows: Amounts, k: number, flow: Flow): number =>
  rows.findIndex((row, i) => i > 0 && !near(row[k] ?? Number.NaN, (rows[i - 1]?.[k] ?? Number.NaN) + flowAt(row, flow)));

/** "So far", "Balance": each row the one above with what it brings in or takes out. */
export function balanceUnkept(was: Table, now: Table): ColumnOff[] {
  if (was.body.length < ROWS || was.heads.length !== now.heads.length) return [];
  const olds = amountsOf(was);
  const columns = was.heads.flatMap((_, k) => (isTyped(was, k) && olds.every((r) => r[k] !== null) && olds.some((r) => r[k] !== 0) ? [k] : []));
  if (columns.length < 2 || columns.length > MOST) return [];
  for (const k of columns.toReversed())
    for (const flow of flowsOf(columns.filter((c) => c !== k))) {
      if (brokenAt(olds, k, flow) >= 0) continue;
      const moves = olds.slice(1).map((r) => flowAt(r, flow));
      // Rows counted one by one are told by themselves.
      if (moves.filter((n) => n !== 0).length < ROWS - 1 || moves.every((n) => Math.abs(n) === 1) || new Set(olds.map((r) => r[k])).size < ROWS) continue;
      const news = amountsOf(now);
      const at = brokenAt(news, k, flow);
      const [place, above, row] = [now.body[at], now.body[at - 1], news[at]];
      if (place === undefined || above === undefined || row === undefined || row[k] === null || news[at - 1]?.[k] == null || Number.isNaN(flowAt(row, flow))) return [];
      const brings = [...flow.plus.map((c) => ["and", c] as const), ...flow.less.map((c) => ["less", c] as const)].filter(([, c]) => row[c] !== 0).map(([word, c]) => ` ${word} ${cellOf(place, c)}`).join("");
      const makes = amountLike((news[at - 1]?.[k] ?? 0) + flowAt(row, flow), cellOf(place, k), thousandsIn(was.body)());
      return [{ kind: "balance", place, column: k, shows: cellOf(place, k), seen: `each row of "${now.heads[k] ?? ""}" went on from the one above it, and this one does not now: ${cellOf(above, k)}${brings} makes ${makes}, not ${cellOf(place, k)}`, figures: now.body.flatMap((p) => [k, ...flow.plus, ...flow.less].map((c) => cellOf(p, c))) }];
    }
  return [];
}

const PLACE = /^(?:place|rank(?:ing)?|position|pos\.?|platz|rang|plaats|puesto|posto)$/iu;
/** "1st", "2", "3=" */
const placeIn = (cell: string): number => Number(/^(\d{1,3})(?:st|nd|rd|th|\.)?$/iu.exec(cell)?.[1] ?? Number.NaN);
/** Places 1, 2, 3 that went by the figures of another column, and do not since one of these is another. */
export function placesUnkept(was: Table, now: Table): ColumnOff[] {
  const k = was.heads.findIndex((h) => PLACE.test(h));
  if (k < 0 || now.heads[k] !== was.heads[k] || was.body.length < ROWS + 1 || !isTyped(was, k)) return [];
  const byPlace = (t: Table): Place[] | null => {
    const rows = t.body.toSorted((a, b) => placeIn(cellOf(a, k)) - placeIn(cellOf(b, k)));
    return rows.every((p, i) => placeIn(cellOf(p, k)) === i + 1) ? rows : null;
  };
  const [olds, news] = [byPlace(was), byPlace(now)];
  if (olds === null || news === null) return [];
  const goes = (rows: readonly Place[], c: number, way: number): number =>
    rows.findIndex((p, i) => i > 0 && !(((amountIn(p, c) ?? Number.NaN) - (amountIn(rows[i - 1] ?? p, c) ?? Number.NaN)) * way > 0));
  const ways = was.heads.flatMap((_, c) => (c === k ? [] : [-1, 1].flatMap((way) => (goes(olds, c, way) < 0 ? [{ c, way }] : []))));
  // Two columns that rise together leave it open which of them the places go by.
  const [by, ...more] = ways;
  if (by === undefined || more.length > 0) return [];
  const at = goes(news, by.c, by.way);
  const [place, above] = [news[at], news[at - 1]];
  const isTied = place !== undefined && above !== undefined && amountIn(place, by.c) === amountIn(above, by.c);
  if (place === undefined || above === undefined || isTied || amountIn(place, by.c) === null || amountIn(above, by.c) === null) return [];
  return [{ kind: "places", place, column: k, shows: cellOf(place, k), seen: `the places went by "${now.heads[by.c] ?? ""}", and ${cellOf(place, by.c)} stands behind ${cellOf(above, by.c)} now, at ${cellOf(place, k)}`, figures: news.map((p) => cellOf(p, by.c)) }];
}

const [YEAR, AGE] = [/^(?:19|20)\d\d$/u, /^\d{1,3}$/u];
/** Years of birth beside ages, "1990" and "41", that all made one year. */
export function agesUnkept(was: Table, now: Table): ColumnOff[] {
  const all = (t: Table, k: number, is: RegExp): boolean => t.body.every((p) => is.test(cellOf(p, k))) && isTyped(t, k);
  const [born, ages] = [YEAR, AGE].map((is) => was.heads.flatMap((_, k) => (all(was, k, is) && all(now, k, is) ? [k] : [])));
  for (const b of born ?? [])
    for (const a of ages ?? []) {
      const sum = (p: Place): number => Number(cellOf(p, b)) + Number(cellOf(p, a));
      const [year, ...more] = new Set(was.body.map(sum));
      if (was.body.length < ROWS || year === undefined || more.length > 0 || new Set(was.body.map((p) => cellOf(p, b))).size < ROWS) continue;
      const had = new Set(was.body.map((p) => p.id));
      // A new child whose birthday is still to come is a year younger than her year of birth says.
      const off = now.body.filter((p) => sum(p) !== year && (had.has(p.id) || sum(p) !== year - 1));
      const [place] = off;
      // All of them a year on: the table was brought up to date.
      if (place === undefined || (off.length > 1 && new Set(now.body.map(sum)).size === 1)) return [];
      return [{ kind: "ages", place, column: a, shows: cellOf(place, a), seen: `"${now.heads[b] ?? ""}" and "${now.heads[a] ?? ""}" made ${year} in every row, and ${cellOf(place, b)} and ${cellOf(place, a)} make ${sum(place)}${off.length > 1 ? `; so do not ${off.length - 1} more` : ""}`, figures: [cellOf(place, b), cellOf(place, a)] }];
    }
  return [];
}

const WORDS = /\p{L}{3}/u;
/** What a list of who may do what has in many a row under two heads. */
const ANSWER = /^(?:yes|true|false|none|all|oui|non|nein|nei|nee|required|optional|allowed|denied)$/u;
const saysTwice = (p: Place, k: number): boolean => ((one, next) => WORDS.test(one) && one === next && !ANSWER.test(one))(cellOf(p, k).toLowerCase(), cellOf(p, k + 1).toLowerCase());
/** Two columns side by side that never held the same words, and do in several rows, since those of the one were written into the other: names taken out for the parts that already stood beside them. */
export function twinsUnkept(was: Table, now: Table): ColumnOff[] {
  const olds = new Map(was.body.map((p) => [p.id, p]));
  const isAsLong = was.body.length === now.body.length;
  const oldOf = (p: Place, n: number): Place | undefined => olds.get(p.id) ?? (isAsLong ? was.body[n] : undefined);
  return now.heads.flatMap((_, k): ColumnOff[] => {
    const stood = (p: Place, n: number): boolean => ((old) => old !== undefined && [k, k + 1].some((c) => cellOf(old, c).toLowerCase() === cellOf(p, c).toLowerCase()))(oldOf(p, n));
    const [place, ...more] = now.body.filter((p, n) => saysTwice(p, k) && stood(p, n));
    if (place === undefined || more.length === 0 || was.body.some((p) => saysTwice(p, k))) return [];
    const shows = cellOf(place, k);
    return [{ kind: "twin", place, column: k, shows, seen: `"${shows}" stands ${underSaid(now, k)} and again ${underSaid(now, k + 1)}, and ${more.length === 1 ? "one more row says" : `${more.length} more rows say`} the same twice, as none did before` }];
  });
}
