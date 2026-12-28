// A few formulas of a large workbook with the cells they read, and nothing else: what a calculator has to be given to work
// them out. Every other formula stands in it as the value it came to.
import type { CellAt, RangeAt, SheetKey } from "@agentic-office/types";
import { keyOf } from "../calc/index.ts";
import type { DependencyGraph } from "../formula/index.ts";
import { withSheets, type CellModel, type CellStore, type SheetModel, type Src, type WorkbookModel } from "../sml/index.ts";

/** A workbook of fewer cells is worked out whole in no time. */
const LARGE = 5_000;

class Excerpt implements CellStore {
  readonly count: number;
  readonly #whole: CellStore;
  readonly #rows: ReadonlyMap<number, readonly CellModel[]>;
  readonly #numbers: readonly number[];

  constructor(whole: CellStore, rows: ReadonlyMap<number, ReadonlyMap<number, CellModel>>) {
    this.#whole = whole;
    this.#rows = new Map([...rows].sort((a, b) => a[0] - b[0]).map(([n, cells]) => [n, [...cells.values()].sort((a, b) => a.at.col - b.at.col)]));
    this.#numbers = [...this.#rows.keys()];
    this.count = [...this.#rows.values()].reduce((n, r) => n + r.length, 0);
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
  srcOf(cell: CellModel): Src {
    return this.#whole.srcOf(cell);
  }
}

/** A formula's cell as if somebody had typed what it came to; undefined for one that has no value. */
function asValue(c: CellModel): CellModel | undefined {
  if (c.formula === null && c.role === "own") return c;
  const v = c.cached;
  if (v === null) return undefined;
  const input: CellModel["input"] = v.kind === "number" ? { kind: "number", n: v.n } : v.kind === "text" ? { kind: "text", s: v.s } : v.kind === "bool" ? { kind: "bool", b: v.b } : { kind: "error", e: v.e };
  return { ...c, input, formula: null, role: "own", cm: null, vm: null };
}

/** The workbook of `formulas` and what they read; null where it is small, or where the text of one does not say what it reads. */
export function excerptOf(model: WorkbookModel, formulas: readonly CellAt[], graph: DependencyGraph): WorkbookModel | null {
  if (model.sheets.reduce((n, s) => n + s.cells.count, 0) < LARGE) return null;
  const own = new Set(formulas.map(keyOf));
  if (graph.opaque.some((at) => own.has(keyOf(at)))) return null;
  const sheets = new Map(model.sheets.map((s) => [s.key, s] as const));
  const kept = new Map<SheetKey, Map<number, Map<number, CellModel>>>(model.sheets.map((s) => [s.key, new Map()]));
  const put = (c: CellModel): void => {
    const rows = kept.get(c.at.sheet);
    const row = rows?.get(c.at.row) ?? new Map<number, CellModel>();
    rows?.set(c.at.row, row.set(c.at.col, c));
  };
  const areas: RangeAt[] = model.sheets.flatMap((s) => s.tables.map((t) => ({ ...t.range, bottom: t.range.top, sheet: s.key })));
  for (const at of formulas) {
    const c = sheets.get(at.sheet)?.cells.get(at.row, at.col);
    if (c?.formula == null || c.role !== "own" || !c.formula.parsed || c.formula.volatile === "indirect") return null;
    areas.push(...graph.precedents(at));
  }
  const read = new Set<string>();
  for (const a of areas) {
    const key = `${a.sheet} ${a.top},${a.left},${a.bottom},${a.right}`;
    const cells = sheets.get(a.sheet)?.cells;
    if (cells === undefined || read.has(key)) continue;
    read.add(key);
    // One cell is looked up; of an area each row that holds anything.
    if (a.top === a.bottom && a.left === a.right) {
      const c = cells.get(a.top, a.left);
      const value = c === undefined ? undefined : asValue(c);
      if (value !== undefined) put(value);
      continue;
    }
    for (const r of cells.rowNumbers()) {
      if (r < a.top) continue;
      if (r > a.bottom) break;
      for (const c of cells.row(r)) {
        const value = c.at.col >= a.left && c.at.col <= a.right ? asValue(c) : undefined;
        if (value !== undefined) put(value);
      }
    }
  }
  for (const at of formulas) {
    const c = sheets.get(at.sheet)?.cells.get(at.row, at.col);
    if (c !== undefined) put(c);
  }
  return withSheets(model, model.sheets.map((s): SheetModel => ({ ...s, cells: new Excerpt(s.cells, kept.get(s.key) ?? new Map()) })));
}
