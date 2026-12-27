// What each row of a table kept between more than two of its columns, "Year" as "Q1" to "Q4" together or "Left" as
// "Budget" less "Spent" and "Promised", and a day that stood as long after another in all rows, as a bill's due day
// does. Certain where every row kept it before; the change may have meant to end it, so each is told to be looked at.
import type { ColumnOff } from "./kept-columns.ts";
import type { Place } from "./places.ts";
import { figureOf } from "./products.ts";
import { momentsIn, orderIn } from "./spans.ts";
import { cellOf, type Table } from "./table-columns.ts";

const listed = (xs: readonly string[]): string => (xs.length < 2 ? xs.join("") : `${xs.slice(0, -1).join(", ")} and ${xs.at(-1) ?? ""}`);

/** Rows that prove it by figures of three digits, and by small ones in a table of few columns. */
const [TOLD, SMALL] = [3, 4];
const [FEW, MOST] = [8, 14];
/** The fewest columns of a run: two are read elsewhere (kept-ways.ts). */
const LEAST = 3;

interface Amount {
  readonly n: number;
  /** Its last digit's worth: 0.01 of "2.50". */
  readonly step: number;
}
const NONE: Amount = { n: 0, step: 1 };
function amountOf(p: Place, k: number): Amount | null {
  const cell = cellOf(p, k);
  if (cell === "" || /^[-–—]$/u.test(cell)) return NONE;
  if (p.formulas?.has(k) === true) return null;
  const f = figureOf(cell);
  if (f === null || f.unit === "%" || f.unit?.includes(" ") === true) return null;
  return { n: Number(f.n) * (/^\s*[(–−-]/u.test(cell) ? -1 : 1), step: 10 ** -(f.n.split(".")[1]?.length ?? 0) };
}
type Row = readonly (Amount | null)[];
const rowsOf = (t: Table): Row[] => t.body.map((p) => t.heads.map((_, k) => amountOf(p, k)));

interface Run {
  readonly of: readonly number[];
  readonly to: number;
  readonly by: "and" | "less";
}
const make = (row: Row, { of, by }: Run): number => of.reduce((n, c, i) => n + (row[c]?.n ?? Number.NaN) * (by === "less" && i > 0 ? -1 : 1), 0);
const keeps = (row: Row, run: Run): boolean => Math.abs(make(row, run) - (row[run.to]?.n ?? Number.NaN)) < 0.0001;

/** The one run that makes the column in every row, in enough rows that chance does not. */
function runOf(rows: readonly Row[], columns: readonly number[], to: number): Run | null {
  const before = columns.slice(0, columns.indexOf(to));
  const telling = new Set(rows.flatMap((r) => (Math.abs(r[to]?.n ?? 0) >= 100 ? [r[to]?.n] : []))).size >= TOLD;
  if (!telling && !(columns.length <= FEW && new Set(rows.map((r) => r[to]?.n)).size >= SMALL - 1 && rows.length >= SMALL)) return null;
  const runs = before.flatMap((_, i) => before.slice(i + LEAST - 1).flatMap((_, j): Run[] => (["and", "less"] as const).map((by) => ({ of: before.slice(i, i + LEAST + j), to, by }))));
  const kept = runs.filter((run) => run.of.every((c) => rows.filter((r) => (r[c]?.n ?? 0) !== 0).length > 1) && rows.every((r) => keeps(r, run)));
  return kept.length === 1 ? (kept[0] ?? null) : null;
}

export function runsUnkept(was: Table, now: Table): ColumnOff[] {
  const olds = rowsOf(was);
  const columns = was.heads.flatMap((_, k) => (olds.length >= TOLD && olds.every((r) => r[k] !== null) && olds.some((r) => r[k]?.n !== 0) ? [k] : []));
  if (columns.length <= LEAST || columns.length > MOST) return [];
  const had = new Map(was.body.map((p) => [p.id, p.text]));
  const news = rowsOf(now);
  return columns.toReversed().flatMap((to): ColumnOff[] => {
    if (was.heads[to] === "" || was.heads[to] !== now.heads[to]) return [];
    const run = runOf(olds, columns, to);
    if (run === null || run.of.some((c) => was.heads[c] === "" || was.heads[c] !== now.heads[c])) return [];
    const lost = news.flatMap((row, i) => {
      const place = now.body[i];
      if (place === undefined || had.get(place.id) === place.text || Number.isNaN(make(row, run)) || row[to] == null || keeps(row, run)) return [];
      // Figures with one decimal may have been rounded each for itself.
      const step = Math.max(...[...run.of, to].map((c) => (row[c]?.step === 1 ? 0 : (row[c]?.step ?? 0))));
      return step > 0.01 && Math.abs(make(row, run) - (row[to]?.n ?? 0)) <= (step * run.of.length) / 2 + 1e-9 ? [] : [{ place, row }];
    });
    const [first, ...more] = lost;
    if (first === undefined) return [];
    const heads = run.of.map((c) => `"${now.heads[c] ?? ""}"`);
    const cells = run.of.map((c) => cellOf(first.place, c) || "0");
    const [kept, made] = run.by === "and" ? [`${heads[0] ?? ""} to ${heads.at(-1) ?? ""} together`, listed(cells)] : [`${heads[0] ?? ""} less ${listed(heads.slice(1))}`, `${cells[0] ?? ""} less ${listed(cells.slice(1))}`];
    const makes = Number(make(first.row, run).toFixed(2));
    const seen = `"${now.heads[to] ?? ""}" was ${kept} in all ${was.body.length} rows, and no longer is ${more.length === 0 ? "here" : `in ${lost.length}, here the first`}: ${made} makes ${makes}, not ${cellOf(first.place, to)}`;
    return [{ kind: "run", place: first.place, column: to, shows: cellOf(first.place, to), seen, figures: lost.map(({ place }) => cellOf(place, to)) }];
  }).slice(0, 1);
}

const DUE = /(?<!\p{L})(?:due|payable|pay by|deadline|expir\p{L}*|valid (?:to|until)|renew\p{L}*|review(?: by| on)?|reminder|fällig\p{L}*|zahlbar\p{L}*|échéance)(?!\p{L})/iu;
interface Day {
  readonly n: number;
  readonly d: number;
  readonly month: number;
}
/** The one day of each cell of a column; null where one gives none, or two. */
function daysOf(t: Table, k: number): (Day | null)[] {
  const order = orderIn(t.body.map((p) => cellOf(p, k)));
  return t.body.map((p) => {
    const [one, ...more] = momentsIn(cellOf(p, k), undefined, order);
    if (one === undefined || more.length > 0 || !one.hasYear) return null;
    const at = new Date(one.n * 86_400_000);
    return { n: one.n, d: at.getUTCDate(), month: at.getUTCFullYear() * 12 + at.getUTCMonth() };
  });
}

/** A due day that stands another time after the day it hangs on than in every row before. */
export function duesUnkept(was: Table, now: Table): ColumnOff[] {
  const to = was.heads.findIndex((h, k) => DUE.test(h) && now.heads[k] === h);
  if (to < 0 || was.body.length < TOLD) return [];
  const [dues, duesNow] = [daysOf(was, to), daysOf(now, to)];
  if (dues.includes(null)) return [];
  for (const [from, head] of was.heads.entries()) {
    if (from === to || now.heads[from] !== head) continue;
    const [days, daysNow] = [daysOf(was, from), daysOf(now, from)];
    if (days.includes(null) || new Set(days.map((x) => x?.n)).size < TOLD) continue;
    const gaps = days.map((x, i) => ({ days: (dues[i]?.n ?? 0) - (x?.n ?? 0), months: x?.d === dues[i]?.d ? (dues[i]?.month ?? 0) - (x?.month ?? 0) : null }));
    const [one] = gaps;
    if (one === undefined || one.days < 2) continue;
    const [inDays, inMonths] = [gaps.every((g) => g.days === one.days), one.months !== null && one.months > 0 && gaps.every((g) => g.months === one.months)];
    if (!inDays && !inMonths) continue;
    const old = new Map(was.body.map((p) => [p.id, p]));
    const lost = now.body.flatMap((place, i) => {
      const [a, b, had] = [daysNow[i], duesNow[i], old.get(place.id)];
      if (a == null || b == null || had === undefined || (cellOf(had, from) === cellOf(place, from)) === (cellOf(had, to) === cellOf(place, to))) return [];
      const isKept = (inDays && b.n - a.n === one.days) || (inMonths && b.d === a.d && b.month - a.month === one.months);
      return isKept ? [] : [{ place, gap: b.n - a.n }];
    });
    const [first, ...more] = lost;
    if (first === undefined) return [];
    const count = (n: number, word: string): string => `${n} ${word}${n === 1 ? "" : "s"}`;
    const after = first.gap < 0 ? `${count(-first.gap, "day")} before it` : first.gap === 0 ? "the same day" : `${count(first.gap, "day")} after it`;
    const seen = `"${now.heads[to] ?? ""}" was ${inDays ? count(one.days, "day") : count(one.months ?? 0, "month")} after "${head}" in all ${was.body.length} rows, and is ${after} ${more.length === 0 ? "here" : `here, and otherwise in ${more.length} more`}`;
    return [{ kind: "due", place: first.place, column: to, shows: cellOf(first.place, to), seen, figures: lost.map(({ place }) => cellOf(place, to)) }];
  }
  return [];
}
