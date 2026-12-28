// The cells of one sheet as CellModel values: each formula read, and each cell's role. A legacy array or a spill over
// more than one cell makes its formula cell the master or anchor and the other cells of its ref members; a data
// table's ref and a pivot table's location make data-table and pivot cells. Members hold results, not input.
import type { Area, RangeAt, SheetKey, XfIndex } from "@agentic-office/types";
import type { SheetNames } from "../formula/index.ts";
import type { RawCell, RawRow, SheetDataRead } from "./cells.ts";
import { formulaOf, masterOf, shownOf, type Master } from "./formulas.ts";
import type { DynamicTest } from "./metadata.ts";
import type { CellModel, CellRole, CellStore, FormulaInfo, Src } from "./model.ts";
import { cells as cellCount } from "./ranges.ts";

/** Formats of a row's cells from left to right, each with how many it has: one object for the rows that have the same. */
export type XfCount = readonly [xf: XfIndex, cells: number];

/** A row's cells with what the whole sheet is told of them, made once for as long as the row stays. */
interface BuiltRow {
  readonly cells: readonly CellModel[];
  /** Its first and last column that hold something; null for none. */
  readonly used: readonly [number, number] | null;
  readonly xfs: readonly XfCount[];
}

class Store implements CellStore {
  readonly count: number;
  readonly #numbers: readonly number[];
  readonly #rows: readonly (readonly CellModel[])[];
  readonly #starts: readonly number[];
  /** The place of each row among the numbers; asked for only where they do not follow one another. */
  #places: ReadonlyMap<number, number> | null = null;
  readonly #isRun: boolean;
  readonly xfs: readonly (readonly XfCount[])[] | null;

  /** `rows` and what tells of them by the ascending `numbers`. */
  constructor(numbers: readonly number[], rows: readonly (readonly CellModel[])[], starts: readonly number[], xfs: readonly (readonly XfCount[])[] | null) {
    [this.#numbers, this.#rows, this.#starts, this.xfs] = [numbers, rows, starts, xfs];
    this.#isRun = (numbers.at(-1) ?? 0) - (numbers[0] ?? 0) === numbers.length - 1;
    let count = 0;
    for (const cells of rows) count += cells.length;
    this.count = count;
  }

  #place(row: number): number {
    if (this.#isRun) return row - (this.#numbers[0] ?? 0);
    this.#places ??= new Map(this.#numbers.map((n, k) => [n, k]));
    return this.#places.get(row) ?? -1;
  }

  get(row: number, col: number): CellModel | undefined {
    const list = this.#rows[this.#place(row)];
    const first = list?.[0];
    if (list === undefined || first === undefined) return undefined;
    // Cells side by side stand at their column's place from the first one on.
    const near = list[col - first.at.col];
    if (near !== undefined && near.at.col === col) return near;
    let lo = 0;
    let hi = list.length - 1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      const c = list[mid];
      if (c === undefined) break;
      if (c.at.col === col) return c;
      if (c.at.col < col) lo = mid + 1;
      else hi = mid - 1;
    }
    return undefined;
  }

  row(row: number): readonly CellModel[] {
    return this.#rows[this.#place(row)] ?? NO_CELLS;
  }

  rowNumbers(): readonly number[] {
    return this.#numbers;
  }

  same(row: number): object | undefined {
    return this.#rows[this.#place(row)];
  }

  srcOf({ at, inRow }: CellModel): Src {
    const start = this.#starts[this.#place(at.row)] ?? 0;
    return { start: start + inRow.start, end: start + inRow.end };
  }
}
const NO_CELLS: readonly CellModel[] = [];

/** A store of cells picked from another's, by row and in the order of their columns. No part's text holds them. */
export function cellsOfRows(rows: ReadonlyMap<number, readonly CellModel[]>): CellStore {
  const numbers = [...rows.keys()].sort((a, b) => a - b);
  return new Store(numbers, numbers.map((n) => rows.get(n) ?? NO_CELLS), [], null);
}

/** The formats of a row's cells; those of `like`, where they are the same, as that object. */
function xfsOf(cells: readonly CellModel[], like: readonly XfCount[] | undefined): readonly XfCount[] {
  const out: [XfIndex, number][] = [];
  for (const c of cells) {
    const last = out.at(-1);
    if (last !== undefined && last[0] === c.xf) last[1]++;
    else out.push([c.xf, 1]);
  }
  return like?.length === out.length && out.every(([xf, n], k) => like[k]?.[0] === xf && like[k][1] === n) ? like : out;
}

/** The formats of a sheet's cells as they are met row by row, each with how many cells have it, some more than once. */
export function* xfCounts(cells: CellStore): Generator<XfCount> {
  const all = cells instanceof Store ? cells.xfs : null;
  // A list has thousands of rows, and most have the formats of the one above.
  let [last, n]: [readonly XfCount[], number] = [[], 0];
  const numbers = cells.rowNumbers();
  for (let k = 0; k <= numbers.length; k++) {
    const own = k === numbers.length ? undefined : (all?.[k] ?? xfsOf(cells.row(numbers[k] ?? 0), last));
    if (own !== last) {
      for (const [xf, count] of last) yield [xf, count * n];
      n = 0;
    }
    n++;
    last = own ?? [];
  }
}

interface Span {
  readonly area: Area;
  readonly master: { readonly row: number; readonly col: number };
  readonly member: CellRole;
}

function spansOf(formulas: ReadonlyMap<RawCell, FormulaInfo>): Span[] {
  const out: Span[] = [];
  for (const [c, f] of formulas) {
    const area = f.spill ?? f.dataTable?.ref ?? null;
    if (area === null || (f.storage !== "data_table" && cellCount(area) < 2)) continue;
    const member: CellRole =
      f.storage === "data_table"
        ? "data_table_member"
        : f.storage === "array"
          ? "array_member"
          : "spill_member";
    out.push({ area, master: c.at, member });
  }
  return out;
}

function roleOf(f: FormulaInfo | null, member: CellRole | undefined): CellRole {
  if (f?.storage === "data_table") return "data_table_member";
  if (f !== null && f.spill !== null && cellCount(f.spill) > 1)
    return f.storage === "array" ? "array_master" : "spill_anchor";
  return member ?? "own";
}

/** Marks every cell inside an area, visiting only the rows that hold cells. */
function mark(
  rows: ReadonlyMap<number, RawCell[]>,
  numbers: readonly number[],
  area: Area,
  role: CellRole,
  roles: Map<RawCell, CellRole>,
): void {
  for (const r of numbers) {
    if (r < area.top) continue;
    if (r > area.bottom) break;
    for (const c of rows.get(r) ?? [])
      if (c.at.col >= area.left && c.at.col <= area.right && !roles.has(c)) roles.set(c, role);
  }
}

export interface BuiltCells {
  readonly store: CellStore;
  readonly used: RangeAt | null;
}

/** The first master of each shared group, by its number. */
function mastersOf(raw: readonly RawRow[]): ReadonlyMap<number, RawCell> {
  const out = new Map<number, RawCell>();
  for (const r of raw) for (const c of r.masters) if (c.f?.si != null && !out.has(c.f.si)) out.set(c.f.si, c);
  return out;
}

const MASTERS = new WeakMap<RawCell, Master>();
function masterRead(c: RawCell): Master | undefined {
  const had = MASTERS.get(c);
  if (had !== undefined || c.f === null) return had;
  const m = masterOf(c.f, c.at);
  MASTERS.set(c, m);
  return m;
}

function modelOf(c: RawCell, f: FormulaInfo | null, role: CellRole): CellModel {
  const member = role !== "own" && role !== "pivot_cell" && f === null;
  const input: CellModel["input"] =
    f !== null && c.f !== null
      ? { kind: "formula", text: shownOf(c.f, f) }
      : member
        ? { kind: "empty" }
        : c.constant;
  return {
    at: c.at,
    input,
    cached: c.cached,
    xf: c.xf,
    formula: f,
    cm: c.cm,
    vm: c.vm,
    rich: c.rich,
    role,
    inRow: c.src,
  };
}

/** What the cells of a row were made with, and what they came to. */
export interface Made {
  readonly named: string;
  readonly dynamic: DynamicTest;
  readonly built: BuiltRow;
  /** The masters its followers were read through, cell by cell; null for a cell that follows none. */
  readonly masters: readonly (RawCell | null)[] | null;
  /** Each formula of it that may lay its answer over other cells. */
  readonly lays: readonly (readonly [RawCell, FormulaInfo])[];
  /** No cell of it is a part of another's answer or of a pivot table. */
  readonly own: boolean;
}

const filled = (c: CellModel): boolean => c.input.kind !== "empty" || c.cached !== null;

function builtRow(cells: readonly CellModel[], like?: readonly XfCount[]): BuiltRow {
  let [left, right] = [Infinity, 0];
  for (const c of cells)
    if (filled(c)) {
      left = Math.min(left, c.at.col);
      right = Math.max(right, c.at.col);
    }
  return { cells, used: right === 0 ? null : [left, right], xfs: xfsOf(cells, like) };
}

/** Each cell once, its first <c>, in the order of the columns. */
function inColumns(cells: readonly CellModel[]): readonly CellModel[] {
  let last = 0;
  for (const c of cells) {
    if (c.at.col <= last) {
      const seen = new Set<number>();
      return cells.filter((x) => !seen.has(x.at.col) && seen.add(x.at.col)).sort((a, b) => a.at.col - b.at.col);
    }
    last = c.at.col;
  }
  return cells;
}

/**
 * A sheet's cells. A cell written twice keeps its first <c>: the store holds one cell per address. `named`: the book's
 * sheets by name and key, which a formula is read with. A row that reads as it did in an earlier draft is the same row.
 */
export function buildCells(
  sheet: SheetKey,
  { list: raw, starts: at }: Pick<SheetDataRead, "list" | "starts">,
  names: SheetNames,
  dynamic: DynamicTest,
  pivots: readonly Area[],
  named: string,
): BuiltCells {
  const masters = mastersOf(raw);
  const followed = (c: RawCell): RawCell | null =>
    c.f?.t === "shared" && c.f.si !== null ? (masters.get(c.f.si) ?? null) : null;
  const formulas = new Map<RawCell, FormulaInfo>();
  const read = (c: RawCell): FormulaInfo | null => {
    if (c.f === null) return null;
    const of = followed(c);
    const master = of === null ? undefined : masterRead(of);
    const own = c.f.si === null || master === undefined ? NO_MASTERS : new Map([[c.f.si, master]]);
    return formulaOf(c.f, c.at, names, own, c.cm !== null && dynamic(c.cm));
  };
  const same = (r: RawRow, had: Made): boolean =>
    had.named === named && had.dynamic === dynamic && (had.masters === null || had.masters.every((m, k) => m === followed(r.cells[k] as RawCell)));
  // First every formula, as one may lay its answer over cells of any row.
  const kept: (Made | null)[] = [];
  for (const r of raw) {
    const had = r.made !== null && same(r, r.made) ? r.made : null;
    kept.push(had);
    if (had !== null) {
      for (const [c, f] of had.lays) formulas.set(c, f);
      continue;
    }
    for (const c of r.cells) {
      const f = read(c);
      if (f !== null) formulas.set(c, f);
    }
  }
  const spans = spansOf(formulas);
  const byRow = new Map<number, RawCell[]>();
  if (spans.length + pivots.length > 0)
    for (const r of raw)
      for (const c of r.cells) {
        const list = byRow.get(c.at.row);
        if (list === undefined) byRow.set(c.at.row, [c]);
        else list.push(c);
      }
  const numbers = [...byRow.keys()].sort((a, b) => a - b);
  const members = new Map<RawCell, CellRole>();
  for (const s of spans) mark(byRow, numbers, s.area, s.member, members);
  for (const p of pivots) mark(byRow, numbers, p, "pivot_cell", members);
  const made: { readonly row: number; readonly start: number; readonly built: BuiltRow }[] = [];
  let isRising = true;
  let [top, bottom, left, right] = [Infinity, 0, Infinity, 0];
  const put = (row: number, start: number, b: BuiltRow): void => {
    isRising &&= row > (made.at(-1)?.row ?? 0);
    made.push({ row, start, built: b });
    if (b.used === null) return;
    top = Math.min(top, row);
    bottom = Math.max(bottom, row);
    left = Math.min(left, b.used[0]);
    right = Math.max(right, b.used[1]);
  };
  // A cell may say another row than the one it stands in, and a row may stand twice: their cells are put together.
  const parted = new Map<number, CellModel[]>();
  const starts = new Map<number, number>();
  let last = 0;
  let seen: Set<number> | null = null;
  for (const [k, r] of raw.entries()) {
    if (r.row <= last) seen ??= new Set(raw.slice(0, k).map((x) => x.row));
    if (seen?.has(r.row) === true || (kept[k] === null && r.cells.some((c) => c.at.row !== r.row))) {
      parted.set(r.row, []);
      for (const c of r.cells) parted.set(c.at.row, []);
    }
    seen?.add(r.row);
    last = Math.max(last, r.row);
  }
  for (const [k, r] of raw.entries()) {
    const [had, start] = [kept[k] ?? undefined, at[k] ?? 0];
    // Whose answer a cell is may change with a row far off.
    const alike = (h: Made): boolean => {
      if (members.size === 0 && h.own) return true;
      const by = new Map(h.built.cells.map((m) => [m.inRow, m]));
      return r.cells.every((c) => {
        const m = by.get(c.src);
        return m === undefined || m.role === roleOf(m.formula, members.get(c));
      });
    };
    if (had !== undefined && !parted.has(r.row) && alike(had)) {
      if (r.cells.length > 0) put(r.row, start, had.built);
      continue;
    }
    const models = r.cells.map((c) => {
      const f = formulas.get(c) ?? had?.built.cells.find((x) => x.inRow === c.src)?.formula ?? null;
      return modelOf(c, f, roleOf(f, members.get(c)));
    });
    if (parted.has(r.row)) {
      for (const c of models) {
        const first = starts.get(c.at.row) ?? start;
        starts.set(c.at.row, first);
        const by = start - first;
        parted.get(c.at.row)?.push({ ...c, inRow: { start: c.inRow.start + by, end: c.inRow.end + by } });
      }
      continue;
    }
    const built = builtRow(inColumns(models), made.at(-1)?.built.xfs);
    if (r.cells.length > 0) put(r.row, start, built);
    const follows = r.cells.map(followed);
    const lays = r.cells.flatMap((c): (readonly [RawCell, FormulaInfo])[] => {
      const f = formulas.get(c);
      return f !== undefined && (f.spill !== null || f.dataTable !== null) ? [[c, f]] : [];
    });
    r.made = { named, dynamic, built, masters: follows.some((m) => m !== null) ? follows : null, lays, own: built.cells.every((c) => c.role === "own") };
  }
  for (const [row, cells] of parted) if (cells.length > 0) put(row, starts.get(row) ?? 0, builtRow(inColumns(cells)));
  const used: RangeAt | null = bottom === 0 ? null : { sheet, top, left, bottom, right };
  if (!isRising) made.sort((a, b) => a.row - b.row);
  return { store: new Store(made.map((m) => m.row), made.map((m) => m.built.cells), made.map((m) => m.start), made.map((m) => m.built.xfs)), used };
}
const NO_MASTERS: ReadonlyMap<number, Master> = new Map();
