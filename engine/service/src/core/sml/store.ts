// The cells of one sheet as CellModel values: each formula read, and each cell's role. A legacy array or a spill over
// more than one cell makes its formula cell the master or anchor and the other cells of its ref members; a data
// table's ref and a pivot table's location make data-table and pivot cells. Members hold results, not input.
import type { Area, RangeAt, SheetKey, XfIndex } from "@agentic-office/types";
import type { SheetNames } from "../formula/index.ts";
import type { RawCell, RowBody, SheetDataRead } from "./cells.ts";
import { formulaOf, masterOf, shownOf, type Master } from "./formulas.ts";
import type { DynamicTest } from "./metadata.ts";
import type { CellModel, CellRole, CellStore, FormulaInfo, Src } from "./model.ts";
import { cells as cellCount } from "./ranges.ts";
import type { XfCount } from "./classes.ts";

class Store implements CellStore {
  readonly count: number;
  readonly #numbers: readonly number[];
  readonly #rows: readonly (readonly CellModel[])[];
  readonly #starts: readonly number[];
  readonly #bodies: readonly object[];
  /** The place of each row among the numbers; null where they follow one another. */
  readonly #places: ReadonlyMap<number, number> | null;

  /** `rows` from left to right, by `numbers`, which rise; `bodies`: what tells each from another. */
  constructor(numbers: readonly number[], rows: readonly (readonly CellModel[])[], starts: readonly number[], bodies: readonly object[]) {
    [this.#numbers, this.#rows, this.#starts, this.#bodies] = [numbers, rows, starts, bodies];
    const isRun = (numbers.at(-1) ?? 0) - (numbers[0] ?? 0) === numbers.length - 1;
    this.#places = isRun ? null : new Map(numbers.map((n, k) => [n, k]));
    let n = 0;
    for (const list of rows) n += list.length;
    this.count = n;
  }

  #place(row: number): number {
    return this.#places === null ? row - (this.#numbers[0] ?? 0) : (this.#places.get(row) ?? -1);
  }

  get(row: number, col: number): CellModel | undefined {
    const list = this.#rows[this.#place(row)];
    if (list === undefined) return undefined;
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
    return this.#rows[this.#place(row)] ?? [];
  }

  rowNumbers(): readonly number[] {
    return this.#numbers;
  }

  same(row: number): object | undefined {
    return this.#bodies[this.#place(row)];
  }

  srcOf(cell: CellModel): Src {
    const start = this.#starts[this.#place(cell.at.row)] ?? 0;
    return { start: start + cell.inRow.start, end: start + cell.inRow.end };
  }
}

/** The looks of a row's cells from left to right, the same object for every row that has them so. */
interface Looks {
  readonly counts: readonly XfCount[];
}
const ROW_LOOKS = new WeakMap<object, Looks>();

function looksOf(cells: readonly CellModel[], met: Map<string, Looks>): Looks {
  const key = cells.map((c) => c.xf).join();
  const had = met.get(key);
  if (had !== undefined) return had;
  const counts = new Map<XfIndex, number>();
  for (const c of cells) counts.set(c.xf, (counts.get(c.xf) ?? 0) + 1);
  const made = { counts: [...counts] };
  met.set(key, made);
  return made;
}

/** The looks of a sheet's cells in the order they are first met, row by row, each with how many cells have it. */
export function* xfCounts(cells: CellStore): Generator<XfCount> {
  // A list has thousands of rows and a few patterns of looks.
  const rows = new Map<Looks, number>();
  const met = new Map<string, Looks>();
  for (const r of cells.rowNumbers()) {
    const own = cells.same(r);
    const looks = (own === undefined ? undefined : ROW_LOOKS.get(own)) ?? looksOf(cells.row(r), met);
    if (own !== undefined) ROW_LOOKS.set(own, looks);
    rows.set(looks, (rows.get(looks) ?? 0) + 1);
  }
  for (const [looks, n] of rows) for (const [xf, count] of looks.counts) yield [xf, count * n];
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

function usedOf(sheet: SheetKey, list: readonly CellModel[]): RangeAt | null {
  let used: RangeAt | null = null;
  for (const c of list) {
    if (c.input.kind === "empty" && c.cached === null) continue;
    const { row, col } = c.at;
    used =
      used === null
        ? { sheet, top: row, left: col, bottom: row, right: col }
        : {
            sheet,
            top: Math.min(used.top, row),
            left: Math.min(used.left, col),
            bottom: Math.max(used.bottom, row),
            right: Math.max(used.right, col),
          };
  }
  return used;
}

export interface BuiltCells {
  readonly store: CellStore;
  readonly used: RangeAt | null;
}

function groupByRow<T extends { readonly at: { readonly row: number } }>(
  items: readonly T[],
): Map<number, T[]> {
  const out = new Map<number, T[]>();
  for (const c of items) {
    const list = out.get(c.at.row);
    if (list === undefined) out.set(c.at.row, [c]);
    else list.push(c);
  }
  return out;
}

/** Every cell's formula, a follower's read through the first master of its si. */
function formulasOf(
  raw: readonly RawCell[],
  names: SheetNames,
  dynamic: DynamicTest,
): Map<RawCell, FormulaInfo> {
  const masters = new Map<number, Master>();
  for (const c of raw)
    if (c.f?.t === "shared" && c.f.si !== null && c.f.text !== "" && !masters.has(c.f.si))
      masters.set(c.f.si, masterOf(c.f, c.at));
  const out = new Map<RawCell, FormulaInfo>();
  for (const c of raw)
    if (c.f !== null)
      out.set(c, formulaOf(c.f, c.at, names, masters, c.cm !== null && dynamic(c.cm)));
  return out;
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
    inRow: c.inRow,
  };
}

/** What the formulas of a sheet are read by beside themselves: the sheets' names, and the formulas that others share. */
interface World {
  readonly named: string;
  readonly dynamic: DynamicTest;
  readonly shared: readonly RawCell[];
  readonly masters: ReadonlyMap<number, Master>;
}
/** `named`: the sheets' names with their keys, as one word. */
export type Beside = Pick<World, "named" | "dynamic">;

/** A row's cells as they were built, and the first and last of them that hold something. */
interface Built {
  readonly world: World;
  readonly cells: readonly CellModel[];
  readonly left: number;
  readonly right: number;
}
const BUILT = new WeakMap<RowBody, Built>();

function builtRow(body: RowBody, names: SheetNames, world: World): Built {
  const had = BUILT.get(body);
  if (had?.world === world) return had;
  const cells = body.cells.map((c) => modelOf(c, c.f === null ? null : formulaOf(c.f, c.at, names, world.masters, c.cm !== null && world.dynamic(c.cm)), "own"));
  const holding = cells.filter((c) => c.input.kind !== "empty" || c.cached !== null);
  const made = { world, cells, left: holding[0]?.at.col ?? Infinity, right: holding.at(-1)?.at.col ?? 0 };
  BUILT.set(body, made);
  return made;
}

/** The cells of a sheet none of whose rows says anything of another's but by a shared formula: each row built once. */
function builtByRow(sheet: SheetKey, { bodies, starts }: SheetDataRead, names: SheetNames, { named, dynamic }: Beside): BuiltCells {
  const shared = bodies.flatMap((b) => b.masters);
  const was = bodies.find((b) => BUILT.has(b));
  const before = was === undefined ? undefined : BUILT.get(was)?.world;
  const isSame = before !== undefined && before.named === named && before.dynamic === dynamic && before.shared.length === shared.length && before.shared.every((c, k) => c === shared[k]);
  const masters = new Map<number, Master>();
  if (!isSame) for (const c of shared) if (c.f?.si != null && !masters.has(c.f.si)) masters.set(c.f.si, masterOf(c.f, c.at));
  const world: World = isSame ? before : { named, dynamic, shared, masters };
  let [top, bottom, left, right] = [Infinity, 0, Infinity, 0];
  const [numbers, rows, at, own]: [number[], (readonly CellModel[])[], number[], RowBody[]] = [[], [], [], []];
  for (const [k, body] of bodies.entries()) {
    if (body.cells.length === 0) continue;
    const row = builtRow(body, names, world);
    numbers.push(body.n);
    rows.push(row.cells);
    at.push(starts[k] ?? 0);
    own.push(body);
    if (row.right === 0) continue;
    [top, bottom, left, right] = [Math.min(top, body.n), body.n, Math.min(left, row.left), Math.max(right, row.right)];
  }
  return { store: new Store(numbers, rows, at, own), used: bottom === 0 ? null : { sheet, top, left, bottom, right } };
}

/** A cell written twice keeps its first <c>: the store holds one cell per address. */
export function buildCells(
  sheet: SheetKey,
  data: SheetDataRead,
  names: SheetNames,
  beside: Beside,
  pivots: readonly Area[],
): BuiltCells {
  const { bodies, starts } = data;
  if (pivots.length === 0 && bodies.every((b, k) => b.isPlain && !b.spans && (k === 0 || b.n > (bodies[k - 1]?.n ?? 0)))) return builtByRow(sheet, data, names, beside);
  const raw = bodies.flatMap((b, k) => b.cells.map((c): RawCell => ({ ...c, inRow: { start: c.inRow.start + (starts[k] ?? 0), end: c.inRow.end + (starts[k] ?? 0) } })));
  const formulas = formulasOf(raw, names, beside.dynamic);
  const byRow = groupByRow(raw);
  const numbers = [...byRow.keys()].sort((a, b) => a - b);
  const members = new Map<RawCell, CellRole>();
  for (const s of spansOf(formulas)) mark(byRow, numbers, s.area, s.member, members);
  for (const p of pivots) mark(byRow, numbers, p, "pivot_cell", members);
  const seen = new Set<number>();
  const models: CellModel[] = [];
  for (const c of raw) {
    const key = c.at.row * 16_385 + c.at.col;
    if (seen.has(key)) continue;
    seen.add(key);
    const f = formulas.get(c) ?? null;
    models.push(modelOf(c, f, roleOf(f, members.get(c))));
  }
  const lists = groupByRow(models);
  const rows = numbers.map((n) => (lists.get(n) ?? []).sort((a, b) => a.at.col - b.at.col));
  // Each cell's element is counted from the start of the part.
  return { store: new Store(numbers, rows, numbers.map(() => 0), rows), used: usedOf(sheet, models) };
}
