// The affected set: the batch's own cells, the formulas a shift or rename rewrote, and every cell whose inputs no
// static graph knows, closed over the cells that read them, the members of an affected spill, and the cells of a data
// table whose frame or input cell is affected.
import type { CellAt, RangeAt, SheetKey } from "@agentic-office/types";
import type { DependencyGraph } from "../formula/index.ts";
import { earlierSheets, eachPart, type CellRows, type FormulaInfo, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { formulasAlike } from "./formulas-alike.ts";
import { modelGraph, type ModelGraph } from "./model-graph.ts";
import { inside } from "./ref-cells.ts";

interface Made {
  readonly model: WorkbookModel;
  readonly graph: ModelGraph;
}
const GRAPHS = new WeakMap<WorkbookModel, ModelGraph>();
/** The graph made last of a workbook that has the sheet. */
const OF_SHEET = new WeakMap<SheetModel, Made>();

/**
 * What reads what in a workbook. A model never changes, so its graph is kept: a check asks for it once a formula. A state
 * that holds the formulas of an earlier one, where other values stand, has that one's very graph.
 */
export function graphOf(model: WorkbookModel): ModelGraph {
  const had = GRAPHS.get(model);
  if (had !== undefined) return had;
  const earlier = new Set(model.sheets.flatMap((s) => [s, ...earlierSheets(s)]).flatMap((s) => OF_SHEET.get(s) ?? []));
  const graph = [...earlier].slice(0, 2).find((e) => formulasAlike(e.model, model))?.graph ?? modelGraph(model);
  GRAPHS.set(model, graph);
  for (const s of model.sheets) OF_SHEET.set(s, { model, graph });
  return graph;
}

/** Whether graphOf has a workbook's graph at hand. */
export const hasGraph = (model: WorkbookModel): boolean => GRAPHS.has(model);

/** Has the graph of the workbook know what these formulas read, by their cells: all of it, so none of them is opaque. */
export function learnReads(model: WorkbookModel, reads: ReadonlyMap<string, readonly RangeAt[]>): void {
  // What they read hangs on values: no other state of the workbook takes this graph over.
  if (reads.size > 0) GRAPHS.set(model, modelGraph(model, reads));
}

interface DataTable {
  readonly ref: RangeAt;
  readonly frame: readonly RangeAt[];
  readonly inputs: readonly CellAt[];
}

/** A file's own data tables are known without a formula made. */
function tablesIn(p: CellRows): readonly NonNullable<FormulaInfo["dataTable"]>[] {
  const { columns } = p;
  if (columns === undefined) return p.rowNumbers().flatMap((r) => p.row(r).flatMap((c) => c.formula?.dataTable ?? []));
  return [...columns.formulas].flatMap(([n, f]) => (f.t === "dataTable" ? (p.cell?.(n).formula?.dataTable ?? []) : []));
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
  const tables = model.sheets.flatMap((s) => eachPart(s.cells, "data tables", [], tablesIn).flat());
  for (const d of tables) {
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
