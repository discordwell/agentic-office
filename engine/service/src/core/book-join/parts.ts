// A sheet with lists side by side, taken apart: where the rows of some columns went by themselves on a side, those columns
// are joined as a sheet of their own, and the others as another. What each part differs in has names of its own here; the
// caller knows them by those of the whole sheet.
import { diffWithin, isWithin, itemOf, rowsOf, rowsOfNow, type AxisMap, type BookDiff, type CellDiff, type SheetDiff, type Span } from "../book-pairs/index.ts";
import type { SheetModel } from "../sml/index.ts";
import { holds } from "./typed.ts";

/** Columns that are joined by themselves, in each version; `left` past `right` where a side has none of them. */
export type Block = Readonly<Record<"base" | "theirs" | "now", Span>>;

/** One part of a sheet: what each side did in its columns, `block`, or in all the others where that is null. */
export interface PartDiff {
  readonly block: Block | null;
  readonly t: SheetDiff;
  readonly n: SheetDiff;
}

const NONE: Span = { left: 1, right: 0 };

export function filledCols(s: SheetModel): ReadonlySet<number> {
  const out = new Set<number>();
  for (const r of s.cells.rowNumbers()) for (const c of s.cells.row(r)) if (!out.has(c.at.col) && holds(c)) out.add(c.at.col);
  return out;
}

/**
 * Whether the columns of a sheet hold a list with names of its own: each row has another, and no formula reads the same
 * row past them, as it would where a blank column only parts the columns of one list.
 */
function isNamed(s: SheetModel, { left, right }: Span): boolean {
  const names = new Set<string>();
  let [first, count] = [0, 0];
  for (const r of s.cells.rowNumbers()) {
    const row = s.cells.row(r);
    const isIn = (col: number): boolean => col >= left && col <= right;
    if (row.some((c) => c.formula?.relative.match(ACROSS)?.some((by) => isIn(c.at.col) !== isIn(c.at.col + Number(by.slice(3, -1)))) === true)) return false;
    const own = row.find((c) => isIn(c.at.col) && holds(c));
    if (own === undefined) continue;
    first ||= own.at.col;
    if (own.at.col !== first || own.formula !== null || own.input.kind !== "text") return false;
    names.add(own.input.s);
    count++;
  }
  return count > 2 && names.size === count;
}
/** A cell of the formula's own row, in the relative form. */
const ACROSS = /(?<![\]\w])RC\[-?\d+\]/gu;

/** The blocks of the base of which a side filled or emptied a row, while the rest of that row stands as it stood. */
function ownRows(d: SheetDiff): readonly Span[] {
  const holdsIn = (s: SheetModel, row: number | null, x: Span): number => (row === null ? 0 : s.cells.row(row).filter((c) => isWithin(x, c.at.col) && holds(c)).length);
  const lone = d.cells.filter((c) => (c.old === undefined || c.now === undefined) && c.was.row > 0);
  if (lone.length === 0) return [];
  return (d.map.blocks?.() ?? []).filter((x) => {
    const rows = new Set(lone.filter((c) => isWithin(x.old, c.was.col)).map((c) => c.was.row));
    const isOne = [...rows].some((r) => { const [had, has] = [holdsIn(d.old, r, x.old), holdsIn(d.now, x.rows.to(r), x.now)]; return Math.min(had, has) === 0 && Math.max(had, has) > 1; });
    return isOne && isNamed(d.old, x.old);
  }).map((x) => x.old);
}

/**
 * The blocks that went by themselves on a side, or got or lost a row of their own there, each with what either side wrote
 * in the blank columns right beside it. Columns that went together on one side and apart on the other are apart. Null where
 * that would part columns with no blank one between them, or the columns themselves stand in another order. `at`: a column
 * of the block that holds something in the base.
 */
function blocksIn(t: SheetDiff, n: SheetDiff): readonly (Block & { readonly at: number })[] | null {
  const spans = [t, n].map((side) => [...side.strips.map((x) => x.old), ...ownRows(side).filter((x) => !side.strips.some((y) => isWithin(y.old, x.left)))]);
  if (spans.every((x) => x.length === 0)) return [];
  if (t.map.cols.reordered.length + n.map.cols.reordered.length > 0) return null;
  const all: { left: number; right: number; at: number; of: string }[] = [];
  let before = { col: 0, of: "" };
  for (const col of [...filledCols(t.old)].sort((a, b) => a - b)) {
    const of = spans.map((x) => x.findIndex((s) => isWithin(s, col))).join();
    if (before.col > 0 && before.col === col - 1 && before.of !== of) return null;
    const last = all.at(-1);
    if (of !== "-1,-1") {
      if (last !== undefined && before.of === of) last.right = col;
      else all.push({ left: col, right: col, at: col, of });
    }
    before = { col, of };
  }
  const base = filledCols(t.old);
  const own = [t, n].map((d) => ({ d, filled: filledCols(d.now) }));
  /** Whether a column that the base left blank has something in a side. */
  const isWritten = (col: number): boolean => !base.has(col) && own.some(({ d, filled }) => filled.has(d.map.cols.to(col) ?? 0));
  for (const [k, x] of all.entries()) {
    while (isWritten(x.right + 1) && x.right + 1 !== all[k + 1]?.left) x.right++;
    let left = x.left;
    while (isWritten(left - 1) && left - 1 !== all[k - 1]?.right) left--;
    // What stands between two lists is of the one before it.
    if (!base.has(left - 1) && left - 1 !== all[k - 1]?.right) x.left = left;
  }
  const inSide = ({ d, filled }: (typeof own)[number], x: Span): Span | null => {
    const at = Array.from({ length: x.right - x.left + 1 }, (_, k) => d.map.cols.to(x.left + k)).filter((c) => c !== null);
    if (at.length === 0) return NONE;
    let [left, right] = [Math.min(...at), Math.max(...at)];
    const isNew = (c: number): boolean => c > 0 && d.map.cols.from(c) === null;
    while (isNew(right + 1)) right++;
    let first = left;
    while (isNew(first - 1)) first--;
    if (first < left && !filled.has(first - 1)) left = first;
    return Array.from({ length: right - left + 1 }, (_, k) => d.map.cols.from(left + k)).every((c) => c === null || isWithin(x, c)) ? { left, right } : null;
  };
  const out: (Block & { at: number })[] = [];
  for (const { left, right, at } of all) {
    const [theirs, now] = own.map((o) => inSide(o, { left, right }));
    if (theirs == null || now == null) return null;
    out.push({ base: { left, right }, theirs, now, at });
  }
  return out;
}

/** The names that the lines of a part have in the whole sheet: those of its cells where only these are told there. */
function namesIn(part: SheetDiff, whole: SheetDiff, told: Map<string, readonly string[]>): void {
  const by = (at: (c: CellDiff) => { readonly row: number; readonly col: number }, isIt: (c: CellDiff) => boolean): ReadonlyMap<string, CellDiff> => new Map(whole.cells.filter(isIt).map((c) => [`${at(c).row},${at(c).col}`, c]));
  const [put, gone] = [by((c) => c.is, (c) => c.now !== undefined), by((c) => c.was, (c) => c.old !== undefined)];
  for (const [kind, lines, all, s, cells, cols] of [["added", part.rowsAdded, whole.rowsAdded, part.now, put, whole.colsAdded], ["removed", part.rowsRemoved, whole.rowsRemoved, part.old, gone, whole.colsRemoved]] as const) {
    const [rows, news] = [new Set(all), new Set(cols)];
    for (const r of lines) {
      const [own, line] = [itemOf[kind](part, "rows", r), itemOf[kind](whole, "rows", r)];
      const each = s.cells.row(r).flatMap((c): (readonly [number, string])[] => {
        if (rows.has(r)) return [[c.at.col, itemOf.within(line, c.at.col)]];
        const cell = cells.get(`${r},${c.at.col}`);
        return cell !== undefined ? [[c.at.col, itemOf.cell(whole, cell)]] : news.has(c.at.col) ? [[c.at.col, itemOf[kind](whole, "cols", c.at.col)]] : [];
      });
      for (const [col, item] of each) told.set(itemOf.within(own, col), [item]);
      if (rows.has(r)) told.set(own, [line]);
      else if (each.length > 0) told.set(own, each.map(([, item]) => item));
    }
  }
  const strip = whole.strips.find((x) => Array.from({ length: x.now.right - x.now.left + 1 }, (_, k) => x.now.left + k).some((c) => part.part?.isIn(c) === true));
  for (const run of [...part.sorts.rows, ...part.map.rows.reordered]) {
    const sort = whole.sorts.rows.find((x) => x.first <= run.last && x.last >= run.first);
    const item = strip !== undefined ? itemOf.strip(whole, strip) : sort === undefined ? null : itemOf.order(whole, "rows", sort);
    if (item !== null) told.set(itemOf.order(part, "rows", run), [item]);
  }
}

/**
 * The parts of a sheet that are joined one by one, first the one whose rows are the sheet's; the whole sheet where none of
 * its columns went by themselves. `told` gets the names that the lines of each have in the whole. Null as in blocksIn.
 */
export function partsOf(did: BookDiff, meanwhile: BookDiff, t: SheetDiff, n: SheetDiff, told: Map<string, readonly string[]>): readonly PartDiff[] | null {
  const blocks = blocksIn(t, n);
  if (blocks === null) return null;
  if (blocks.length === 0) return [{ block: null, t, n }];
  const within = (d: BookDiff, s: SheetDiff, side: "theirs" | "now", block: (typeof blocks)[number] | null): SheetDiff => {
    const isIn = (of: keyof Block) => (col: number): boolean => (block === null ? !blocks.some((x) => isWithin(x[of], col)) : isWithin(block[of], col));
    const rows: AxisMap = block === null ? s.map.rows : (s.strips.find((x) => isWithin(x.old, block.at))?.rows ?? s.map.rows);
    const part = diffWithin(d, s, { name: `|${block?.base.left ?? ""}`, isIn: isIn(side) }, isIn("base"), rows);
    namesIn(part, s, told);
    return part;
  };
  return [null, ...blocks].map((block) => ({ block, t: within(did, t, "theirs", block), n: within(meanwhile, n, "now", block) }));
}

/** Where a cell of the base stands on a side. */
export const nowOf = (s: SheetDiff, at: { readonly row: number; readonly col: number }): { readonly row: number; readonly col: number } | null => {
  const [row, col] = [rowsOf(s.map, at.col).to(at.row), s.map.cols.to(at.col)];
  return row === null || col === null ? null : { row, col };
};
/** Where a cell of a side stood in the base. */
export const baseOf = (map: SheetDiff["map"], at: { readonly row: number; readonly col: number }): { readonly row: number; readonly col: number } | null => {
  const [row, col] = [rowsOfNow(map, at.col).from(at.row), map.cols.from(at.col)];
  return row === null || col === null ? null : { row, col };
};
