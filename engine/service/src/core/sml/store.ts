// The cells of one sheet as CellModel values: each formula read, and each cell's role. A legacy array or a spill over
// more than one cell makes its formula cell the master or anchor and the other cells of its ref members; a data
// table's ref and a pivot table's location make data-table and pivot cells. Members hold results, not input.
import type { Area, RangeAt, SheetKey } from "@agentic-office/types";
import type { SheetNames } from "../formula/index.ts";
import type { RawCell } from "./cells.ts";
import { formulaOf, masterOf, shownOf, type Master } from "./formulas.ts";
import type { DynamicTest } from "./metadata.ts";
import type { CellModel, CellRole, CellStore, FormulaInfo } from "./model.ts";
import { cells as cellCount } from "./ranges.ts";

class Store implements CellStore {
  readonly count: number;
  readonly #rows: ReadonlyMap<number, readonly CellModel[]>;
  readonly #numbers: readonly number[];

  constructor(rows: Map<number, CellModel[]>) {
    for (const list of rows.values()) list.sort((a, b) => a.at.col - b.at.col);
    this.#rows = rows;
    this.#numbers = [...rows.keys()].sort((a, b) => a - b);
    let n = 0;
    for (const list of rows.values()) n += list.length;
    this.count = n;
  }

  get(row: number, col: number): CellModel | undefined {
    const list = this.#rows.get(row);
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
    return this.#rows.get(row) ?? [];
  }

  rowNumbers(): readonly number[] {
    return this.#numbers;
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
    src: c.src,
  };
}

/** A cell written twice keeps its first <c>: the store holds one cell per address. */
export function buildCells(
  sheet: SheetKey,
  raw: readonly RawCell[],
  names: SheetNames,
  dynamic: DynamicTest,
  pivots: readonly Area[],
): BuiltCells {
  const formulas = formulasOf(raw, names, dynamic);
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
  return { store: new Store(groupByRow(models)), used: usedOf(sheet, models) };
}
