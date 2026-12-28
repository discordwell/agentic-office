// A long sheet cut down to what tells how one of its rows is shown: the head of the list the row stands in, the rows
// round it, and the list's end, set under one another as if those between were not there. Laying out fifty thousand
// rows to name the line of one takes seconds.
import type { Area, RangeAt } from "@agentic-office/types";
import type { CellModel, CellStore, LineProps, SheetModel } from "../../core/sml/index.ts";

/** From this many rows on a sheet is long. */
export const LONG = 2_000;
/** The rows kept of the head and the foot of the list, and on either side of the row. */
const HEAD = 300;
const ROUND = 60;
/** Of so many rows asked for together fewer are kept round each. */
const MANY = 8;
const ROUND_OF_MANY = 15;
/** A list is taken to go on over as many blank rows. */
const GAP = 3;

export interface Cut {
  readonly sheet: SheetModel;
  /** Where a row of the long sheet stands in the short one, and the other way round; null for one that is not in it. */
  readonly at: (row: number) => number | null;
  readonly from: (row: number) => number;
  /** So many rows it is of. */
  readonly length: number;
}

class ShortStore implements CellStore {
  readonly count: number;
  readonly #rows: ReadonlyMap<number, readonly CellModel[]>;
  readonly #numbers: readonly number[];

  constructor(rows: ReadonlyMap<number, readonly CellModel[]>) {
    this.#rows = rows;
    this.#numbers = [...rows.keys()];
    this.count = [...rows.values()].reduce((n, r) => n + r.length, 0);
  }
  get(row: number, col: number): CellModel | undefined {
    return this.#rows.get(row)?.find((c) => c.at.col === col);
  }
  row(row: number): readonly CellModel[] {
    return this.#rows.get(row) ?? [];
  }
  rowNumbers(): readonly number[] {
    return this.#numbers;
  }
  same(): undefined {
    return undefined;
  }
  /** It is no part's: nobody writes it. */
  srcOf(): never {
    throw new RangeError("a sheet cut short has no part");
  }
}

/** The first and the last row of the list that `row` stands in, by the rows that hold anything. */
function listRound(numbers: readonly number[], row: number): readonly [number, number] {
  let [lo, hi] = [0, numbers.length];
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if ((numbers[mid] ?? 0) < row) lo = mid + 1;
    else hi = mid;
  }
  let [a, b] = [Math.min(lo, numbers.length - 1), Math.min(lo, numbers.length - 1)];
  while (a > 0 && (numbers[a] ?? 0) - (numbers[a - 1] ?? 0) <= GAP + 1) a--;
  while (b < numbers.length - 1 && (numbers[b + 1] ?? 0) - (numbers[b] ?? 0) <= GAP + 1) b++;
  return [numbers[a] ?? row, numbers[b] ?? row];
}

/** The parts of a sheet that show how each of `asked`, rows of it, is laid out: `sizes` as HEAD and ROUND. */
export function cutRound(sheet: SheetModel, asked: readonly number[], { head, round }: { readonly head: number; readonly round: number } = { head: HEAD, round: asked.length > MANY ? ROUND_OF_MANY : ROUND }): Cut {
  const pieces: [number, number][] = [];
  const parts: (readonly [number, number])[] = [];
  let list: readonly [number, number] = [0, 0];
  for (const row of [...asked].sort((a, b) => a - b)) {
    parts.push([row - round, row + round]);
    if (list[0] <= row && row <= list[1]) continue;
    list = listRound(sheet.cells.rowNumbers(), row);
    const [first, last] = list;
    parts.push([first - GAP - 1, first + head], [last - round, last + GAP + 1]);
  }
  for (const [a, b] of parts.sort((x, y) => x[0] - y[0])) {
    const from = Math.max(1, a);
    const before = pieces.at(-1);
    if (before !== undefined && from <= before[1] + 1) before[1] = Math.max(before[1], b);
    else pieces.push([from, b]);
  }
  const starts: number[] = [];
  let next = 1;
  for (const [a, b] of pieces) {
    starts.push(next);
    next += b - a + 1;
  }
  const at = (n: number): number | null => {
    const k = pieces.findIndex(([a, b]) => n >= a && n <= b);
    return k < 0 ? null : (starts[k] ?? 1) + n - (pieces[k]?.[0] ?? 1);
  };
  const from = (n: number): number => {
    const k = starts.findLastIndex((s) => s <= n);
    return (pieces[k]?.[0] ?? 1) + n - (starts[k] ?? 1);
  };
  /** An area over the rows that are kept of it; null for one with none. */
  const area = <T extends Area>(r: T): T | null => {
    const tops = pieces.flatMap(([a, b], k) => (r.top <= b && r.bottom >= a ? [[(starts[k] ?? 1) + Math.max(a, r.top) - a, (starts[k] ?? 1) + Math.min(b, r.bottom) - a] as const] : []));
    const [top, end] = [tops[0]?.[0], tops.at(-1)?.[1]];
    return top === undefined || end === undefined ? null : { ...r, top, bottom: end };
  };
  const areas = (all: readonly RangeAt[]): RangeAt[] => all.flatMap((r) => area(r) ?? []);
  const rows = new Map<number, readonly CellModel[]>();
  const props = new Map<number, LineProps>();
  const byHand = new Set<number>();
  for (const [k, [a, b]] of pieces.entries())
    for (let n = a; n <= b; n++) {
      const [cells, own] = [sheet.cells.row(n), sheet.rows.get(n)];
      const to = (starts[k] ?? 1) + n - a;
      if (cells.length > 0) rows.set(to, cells.map((c) => ({ ...c, at: { ...c.at, row: to } })));
      if (own !== undefined) props.set(to, own);
      if (sheet.heightsByHand.has(n)) byHand.add(to);
    }
  const short: SheetModel = {
    ...sheet,
    cells: new ShortStore(rows),
    rows: props,
    heightsByHand: byHand,
    used: sheet.used === null ? null : area(sheet.used),
    merges: areas(sheet.merges),
    tables: sheet.tables.flatMap((t) => { const range = area(t.range); return range === null ? [] : [{ ...t, range }]; }),
    validations: sheet.validations.flatMap((v) => { const over = areas(v.at); return over.length === 0 ? [] : [{ ...v, at: over }]; }),
    conditional: sheet.conditional.flatMap((c) => { const over = areas(c.at); return over.length === 0 ? [] : [{ ...c, at: over }]; }),
    hyperlinks: sheet.hyperlinks.flatMap((h) => { const over = area(h.at); return over === null ? [] : [{ ...h, at: over }]; }),
    autoFilter: sheet.autoFilter === null ? null : area(sheet.autoFilter),
    notes: sheet.notes.flatMap((n) => { const to = at(n.at.row); return to === null ? [] : [{ ...n, at: { ...n.at, row: to } }]; }),
  };
  return { sheet: short, at, from, length: next - 1 };
}
