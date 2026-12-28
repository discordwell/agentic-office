// The affected set: the batch's own cells, the formulas a shift or rename rewrote, and every cell whose inputs no
// static graph knows, closed over the cells that read them, the members of an affected spill, and the cells of a data
// table whose frame or input cell is affected.
import type { CellAt, RangeAt, SheetKey } from "@agentic-office/types";
import {
  dependencyGraph,
  readFormula,
  type DependencyGraph,
  type SheetNames,
  type StructuredRef,
} from "../formula/index.ts";
import type { CellModel, FormulaInfo, TableModel, WorkbookModel } from "../sml/index.ts";
import { formulaCells, keyOf } from "./cells.ts";

export function sheetNamesOf(model: WorkbookModel): SheetNames {
  const keys = new Map(model.sheets.map((s) => [s.name.toLowerCase(), s.key] as const));
  return { key: (name) => keys.get(name.toLowerCase()) ?? null };
}

function inside(r: RangeAt, at: CellAt): boolean {
  return (
    r.sheet === at.sheet &&
    at.row >= r.top &&
    at.row <= r.bottom &&
    at.col >= r.left &&
    at.col <= r.right
  );
}

function tableOf(model: WorkbookModel, ref: StructuredRef, at: CellAt): TableModel | undefined {
  const tables = model.sheets.flatMap((s) => s.tables);
  if (ref.table === null) return tables.find((t) => inside(t.range, at));
  const name = ref.table.toLowerCase();
  return tables.find((t) => t.name.toLowerCase() === name);
}

/** The cells a structured reference reads, or null when no table of its name exists. */
export function tableCells(model: WorkbookModel, ref: StructuredRef, at: CellAt): RangeAt[] | null {
  const t = tableOf(model, ref, at);
  if (t === undefined) return null;
  const r = t.range;
  const dataTop = r.top + (t.header ? 1 : 0);
  const dataBottom = r.bottom - (t.totals ? 1 : 0);
  const rows: Record<StructuredRef["item"], readonly [number, number]> = {
    data: [dataTop, dataBottom],
    headers: [r.top, r.top],
    totals: [r.bottom, r.bottom],
    all: [r.top, r.bottom],
    this_row: [at.row, at.row],
    headers_data: [r.top, dataBottom],
    data_totals: [dataTop, r.bottom],
  };
  const index = (name: string | null): number =>
    name === null ? -1 : t.columns.findIndex((c) => c.name.toLowerCase() === name.toLowerCase());
  const first = index(ref.column);
  const last = ref.toColumn === null ? first : index(ref.toColumn);
  if (ref.column !== null && (first < 0 || last < 0)) return null;
  const [top, bottom] = rows[ref.item];
  return [
    {
      sheet: r.sheet,
      top,
      bottom,
      left: ref.column === null ? r.left : r.left + Math.min(first, last),
      right: ref.column === null ? r.right : r.left + Math.max(first, last),
    },
  ];
}

const graphs = new WeakMap<WorkbookModel, DependencyGraph>();

/** Whether graphOf has a workbook's graph at hand. */
export const hasGraph = (model: WorkbookModel): boolean => graphs.has(model);

/** A graph with the formulas it was made of, and all else that says what they read. */
interface Made {
  readonly formulas: readonly CellModel[];
  readonly beside: string;
  readonly graph: DependencyGraph;
}
/** The graph made last of a workbook's drafts, by a few of its formulas, most of which a draft shares with the one before. */
const LAST = new WeakMap<FormulaInfo, Made>();
const markers = (formulas: readonly CellModel[]): FormulaInfo[] =>
  [0, formulas.length >> 1, formulas.length - 1].flatMap((k) => formulas[k]?.formula ?? []);

const besideOf = (model: WorkbookModel): string =>
  JSON.stringify([
    model.sheets.map((s) => [s.key, s.name, s.tables.map((t) => [t.name, t.range, t.header, t.totals, t.columns.map((c) => c.name)])]),
    model.names.map((n) => [n.name, n.scope, n.formula]),
  ]);
const sameFormula = (a: CellModel, b: CellModel | undefined): boolean =>
  b !== undefined &&
  (a.formula === b.formula || a.formula?.stored === b.formula?.stored) &&
  a.at.row === b.at.row && a.at.col === b.at.col && a.at.sheet === b.at.sheet;

/**
 * What reads what in a workbook. A model never changes, so its graph is kept: a check asks for it once a formula. A
 * draft that holds the formulas of the one before, where other values stand, has its graph.
 */
export function graphOf(model: WorkbookModel): DependencyGraph {
  const had = graphs.get(model);
  if (had !== undefined) return had;
  const formulas = formulaCells(model);
  const beside = besideOf(model);
  const last = markers(formulas).map((f) => LAST.get(f)).find((m) => m !== undefined);
  const same = last?.beside === beside && last.formulas.length === formulas.length && formulas.every((c, k) => sameFormula(c, last.formulas[k]));
  const graph = last !== undefined && same ? last.graph : graphFor(model);
  for (const f of markers(formulas)) LAST.set(f, { formulas, beside, graph });
  graphs.set(model, graph);
  return graph;
}

/** Has the graph of the workbook know what these formulas read, by their cells: all of it, so none of them is opaque. */
export function learnReads(model: WorkbookModel, reads: ReadonlyMap<string, readonly RangeAt[]>): void {
  if (reads.size > 0) graphs.set(model, graphFor(model, reads));
}

function graphFor(model: WorkbookModel, learned?: ReadonlyMap<string, readonly RangeAt[]>): DependencyGraph {
  const names = sheetNamesOf(model);
  const formulas = function* () {
    for (const c of formulaCells(model)) if (c.formula !== null) yield { at: c.at, reading: c.formula };
  };
  return dependencyGraph({
    sheets: model.sheets.map((s) => s.key),
    formulas: formulas(),
    names: model.names.map((n) => ({
      name: n.name,
      scope: n.scope,
      reading: readFormula(n.formula, names),
    })),
    table: (ref, at) => tableCells(model, ref, at),
    ...(learned === undefined ? {} : { learned: (at) => learned.get(keyOf(at)) }),
  });
}

interface DataTable {
  readonly ref: RangeAt;
  readonly frame: readonly RangeAt[];
  readonly inputs: readonly CellAt[];
}

/** Each data table with its frame: the row above and the column to the left, which hold its formulas and inputs. */
function dataTables(model: WorkbookModel): readonly DataTable[] {
  const made = tables.get(model) ?? dataTablesIn(model);
  tables.set(model, made);
  return made;
}
const tables = new WeakMap<WorkbookModel, readonly DataTable[]>();

function dataTablesIn(model: WorkbookModel): DataTable[] {
  const out: DataTable[] = [];
  for (const c of formulaCells(model)) {
    const d = c.formula?.dataTable;
    if (d == null) continue;
    const r = d.ref;
    const sheet: SheetKey = r.sheet;
    out.push({
      ref: r,
      frame: [
        { sheet, top: r.top - 1, bottom: r.top - 1, left: r.left - 1, right: r.right },
        { sheet, top: r.top - 1, bottom: r.bottom, left: r.left - 1, right: r.left - 1 },
      ],
      inputs: d.r2 === null ? [d.r1] : [d.r1, d.r2],
    });
  }
  return out;
}

function cellsIn(model: WorkbookModel, r: RangeAt): CellAt[] {
  const sheet = model.sheets.find((s) => s.key === r.sheet);
  const out: CellAt[] = [];
  for (const row of sheet?.cells.rowNumbers() ?? []) {
    if (row < r.top || row > r.bottom) continue;
    for (const c of sheet?.cells.row(row) ?? [])
      if (c.at.col >= r.left && c.at.col <= r.right) out.push(c.at);
  }
  return out;
}

const same = (a: CellAt, b: CellAt): boolean =>
  a.sheet === b.sheet && a.row === b.row && a.col === b.col;

/**
 * The affected cells: formula cells, spill and array members, and data-table cells, the seeds among them; `opaque`: the
 * formulas that may read any cell, all of them where it is left out.
 */
export function affectedSet(
  model: WorkbookModel,
  graph: DependencyGraph,
  seeds: Iterable<CellAt>,
  opaque: readonly CellAt[] = graph.opaque,
): readonly CellAt[] {
  const tables = dataTables(model);
  const sheets = new Map(model.sheets.map((s) => [s.key, s] as const));
  const also = function* (at: CellAt): Iterable<CellAt> {
    const spill = sheets.get(at.sheet)?.cells.get(at.row, at.col)?.formula?.spill;
    if (spill != null) yield* cellsIn(model, spill);
    for (const t of tables)
      if (t.frame.some((f) => inside(f, at)) || t.inputs.some((i) => same(i, at)))
        yield* cellsIn(model, t.ref);
  };
  return graph.closure([...seeds, ...opaque], also);
}
