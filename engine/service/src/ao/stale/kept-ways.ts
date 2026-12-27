// What every row of a table kept between its columns besides a product and a plain rate: one column less another, two
// together, metres beside feet at whatever rate, a change or a share in percent.
import { COLUMNS, isFull, isTelling, keeps, slack, unkept, valueOf, type Row, type Rule, type Table, type Unkept } from "./kept-relation.ts";

/** Rows of telling figures that prove a relation, and rows of small ones in a table of few columns. */
const [TOLD, SMALL] = [3, 4];
/** Columns of figures past which small numbers make one another by chance. */
const FEW = 6;
/** How wide the rates that fit all rows may lie apart for the rate to be known. */
const SURE = 0.02;

interface Way {
  readonly of: readonly number[];
  readonly rule: Rule;
  readonly by: (heads: readonly string[]) => string;
  /** One rate for all rows, which they may all have changed for another. */
  readonly isRate?: true;
}

const two = (i: number, j: number, now: (a: string, b: string) => string, n: (a: number, b: number) => number): Rule => (row) => {
  const [a, b] = [row[i], row[j]];
  if (a == null || b == null) return null;
  const is = n(valueOf(a), valueOf(b));
  return Number.isFinite(is) ? { now: now(a.text, b.text), n: is, give: 0 } : null;
};
const less = (i: number, j: number): Way => ({ of: [i, j], rule: two(i, j, (a, b) => `${a} less ${b}`, (a, b) => a - b), by: ([a = "", b = ""]) => `${a} less ${b}` });
const both = (i: number, j: number): Way => ({ of: [i, j], rule: two(i, j, (a, b) => `${a} and ${b}`, (a, b) => a + b), by: ([a = "", b = ""]) => `${a} and ${b} together` });
const change = (i: number, j: number): Way => ({ of: [i, j], rule: two(i, j, (a, b) => `from ${a} to ${b}`, (a, b) => (Math.abs(b - a) / a) * 100), by: ([a = "", b = ""]) => `the change from ${a} to ${b}` });
const share = (i: number, j: number): Way => ({ of: [i, j], rule: two(i, j, (a, b) => `${a} of ${b}`, (a, b) => (a / b) * 100), by: ([a = "", b = ""]) => `${a} of ${b} in percent` });

/** What a figure may be off by from what it was rounded from: a whole number is taken as counted. */
const loose = (f: Parameters<typeof slack>[0]): number => (slack(f) < 0.5 ? slack(f) : 0);
/** The rate at which all these rows have `to` of `from`, where they leave no doubt of it. */
function anyRate(rows: readonly Row[], from: number, to: number): Way | null {
  const spans = rows.flatMap((row) => {
    const [a, c] = [row[from], row[to]];
    return a == null || c == null || valueOf(a) === 0 ? [] : [[(valueOf(c) - slack(c)) / (valueOf(a) + loose(a)), (valueOf(c) + slack(c)) / (valueOf(a) - loose(a))] as const];
  });
  const [least, most] = [Math.max(...spans.map(([l]) => l)), Math.min(...spans.map(([, m]) => m))];
  const rate = (least + most) / 2;
  if (!(least > 0) || least > most || most - least > SURE * rate || Math.abs(rate - 1) < SURE) return null;
  const shown = String(Number(rate.toPrecision(3)));
  return {
    of: [from],
    rule: (row) => {
      const a = row[from];
      return a == null ? null : { now: `${shown} times ${a.text}`, n: valueOf(a) * rate, give: (valueOf(a) * (most - least)) / 2 + loose(a) * rate };
    },
    by: ([a = ""]) => `some ${shown} times ${a}`,
    isRate: true,
  };
}

/** The rows that prove a way: none that breaks it, and enough that chance does not make so many. */
function proved({ was, all }: Table, { of, rule }: Way, to: number, isFew: boolean): number[] {
  const full = all.filter((k) => isFull(was(k), of) && was(k)[to] != null);
  if (!full.every((k) => keeps(was(k), rule, to))) return [];
  const distinct = (ks: readonly number[]): number => new Set(ks.map((k) => of.map((c) => was(k)[c]?.n).join(" "))).size;
  const told = full.filter((k) => isTelling(was(k)[to]) || of.every((c) => isTelling(was(k)[c])));
  return distinct(told) >= TOLD || (isFew && distinct(full) >= SMALL && new Set(full.map((k) => was(k)[to]?.n)).size > 1) ? full : [];
}

export function otherWays(table: Table, thousands: () => string): Unkept[] {
  const rows = table.all.map(table.was);
  const changed = table.changed.map(table.was);
  const columns = [...new Set(changed.flatMap((r) => r.flatMap((f, c) => (f === null ? [] : [c]))))].toSorted((a, b) => a - b);
  if (table.changed.length === 0 || columns.length < 2 || columns.length > COLUMNS) return [];
  /** Shares of a whole hang on its total, which is another matter. */
  const isWhole = (c: number): boolean => {
    const all = rows.flatMap((r) => (r[c] == null ? [] : [Number(r[c].n)]));
    return all.includes(100) || Math.abs(all.reduce((n, x) => n + x, 0) - 100) <= all.length / 2;
  };
  const isPercent = (c: number): boolean => rows.some((r) => r[c]?.unit === "%");
  const [plain, percents] = [columns.filter((c) => !isPercent(c)), columns.filter(isPercent)];
  const pairs = (all: readonly number[]): (readonly [number, number])[] => all.flatMap((i) => all.flatMap((j) => (i === j ? [] : [[i, j] as const])));
  const isFew = columns.length <= FEW;
  const first = (to: number, ways: readonly (Way | null)[]): Unkept[] => {
    for (const way of ways) {
      if (way === null || !changed.every((r) => !isFull(r, way.of) || r[to] == null || keeps(r, way.rule, to))) continue;
      const had = proved(table, way, to, isFew);
      if (had.length === 0 || (way.isRate === true && had.filter((k) => { const now = table.now(k); return now !== null && isFull(now, way.of) && now[to] != null && keeps(now, way.rule, to); }).length * 2 < had.length)) continue;
      const lost = unkept(table, way.rule, way.of, to, had, way.by, thousands);
      if (lost.length > 0) return lost;
    }
    return [];
  };
  const found = [
    // What stands last in a row is worked out from what stands before it.
    ...plain.toReversed().flatMap((to) => { const before = plain.filter((c) => c < to); return first(to, [...pairs(before).map(([i, j]) => less(i, j)), ...pairs(before).filter(([i, j]) => i < j).map(([i, j]) => both(i, j)), ...before.map((c) => anyRate(rows, c, to))]); }),
    ...percents.flatMap((to) => first(to, [...pairs(plain).map(([i, j]) => change(i, j)), ...pairs(plain).map(([i, j]) => share(i, j)), ...(isWhole(to) ? [] : plain.map((c) => anyRate(rows, c, to)))])),
  ];
  const said = new Set<string>();
  return found.filter((u) => { const ids = u.rows.map((r) => r.id); const isNew = !ids.some((id) => said.has(id)); ids.forEach((id) => said.add(id)); return isNew; });
}
