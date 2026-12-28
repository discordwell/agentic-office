// The column a run of rows is in the order of.
import type { CellModel, SheetModel } from "../sml/index.ts";
import type { AxisMap } from "./sheet-map.ts";
import type { Reordered } from "./line-map.ts";

type Key = readonly [rank: number, n: number, s: string];
const collator = new Intl.Collator("en", { sensitivity: "accent" });
function keyOf(c: CellModel | undefined): Key | null {
  const v = c?.cached ?? null;
  if (v === null || (v.kind === "text" && v.s === "")) return null;
  return v.kind === "number" ? [0, v.n, ""] : v.kind === "text" ? [1, 0, v.s] : v.kind === "bool" ? [2, Number(v.b), ""] : [3, 0, ""];
}
const compare = (a: Key, b: Key): number => a[0] - b[0] || a[1] - b[1] || collator.compare(a[2], b[2]);

const NONE: ReadonlySet<number> = new Set();

export interface SortedBy {
  readonly col: number;
  readonly descending: boolean;
}

/**
 * The first column whose cells rise or fall all down these rows, empty ones last, with the way they go; null for none.
 * `past`: columns that say nothing of the order, as one that only counts the rows.
 */
export function sortedBy(s: SheetModel, first: number, last: number, past: ReadonlySet<number> = NONE): SortedBy | null {
  const { left, right } = s.used ?? { left: 1, right: 0 };
  for (let col = left; col <= right; col++) {
    if (past.has(col)) continue;
    let [up, down, before] = [true, true, null as Key | null];
    let isEmpty = false;
    let steps = 0;
    for (let row = first; row <= last && (up || down); row++) {
      const key = keyOf(s.cells.get(row, col));
      if (key === null) isEmpty = true;
      else if (isEmpty) up = down = false;
      else {
        const d = before === null ? 0 : compare(before, key);
        if (d > 0) up = false;
        if (d < 0) down = false;
        if (d !== 0) steps++;
        before = key;
      }
    }
    if (steps > 0 && (up || down)) return { col, descending: down };
  }
  return null;
}

/** The columns that order rows of both sheets the same way, as one that counts them does: none tells what was sorted by. */
export function orderBoth(old: SheetModel, a: readonly [number, number], now: SheetModel, b: readonly [number, number]): ReadonlySet<number> {
  const all = (s: SheetModel, [first, last]: readonly [number, number]): Map<number, boolean> => {
    const cols = new Map<number, boolean>();
    for (let by = sortedBy(s, first, last); by !== null; by = sortedBy(s, first, last, new Set(cols.keys()))) cols.set(by.col, by.descending);
    return cols;
  };
  const [x, y] = [all(old, a), all(now, b)];
  return new Set([...x].flatMap(([col, descending]) => (y.get(col) === descending ? [col] : [])));
}

/** The runs of a map's rows in another order, two of one list as one where a column orders the list in either sheet. */
export function sortsOf(old: SheetModel, now: SheetModel, rows: AxisMap): readonly Reordered[] {
  const out: Reordered[] = [];
  const end = (r: Reordered): number => rows.place(r.last) ?? r.to;
  for (const r of rows.reordered) {
    const before = out.at(-1);
    const isOneList = before !== undefined && Array.from({ length: r.to - end(before) }, (_, k) => end(before) + k).every((n) => now.cells.row(n).length > 0);
    if (before !== undefined && isOneList && (sortedBy(now, before.to, end(r)) ?? sortedBy(old, before.first, r.last)) !== null) out[out.length - 1] = { ...before, last: r.last };
    else out.push(r);
  }
  return out;
}
