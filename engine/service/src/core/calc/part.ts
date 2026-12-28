// The part of a workbook that some of its formulas hang on: those formulas, the cells they read, and in turn the
// formulas among these, each as its value where that is known. The engine works the part out to the values it works the
// whole workbook out to, and takes the time of the part.
import type { EngineValue } from "@agentic-office/contracts";
import type { CellAt, RangeAt, SheetKey } from "@agentic-office/types";
import { tokenizeFormula, type DependencyGraph } from "../formula/index.ts";
import { eachPart, once, type CellModel, type CellRows, type CellStore, type SheetModel, type WorkbookModel } from "../sml/index.ts";
import { cellsIn, formulaCells } from "./cells.ts";

/** What the engine does by these hangs on how many sheets there are, or on more than the workbook's cells. */
const OF_THE_BOOK: ReadonlySet<string> = new Set(["SHEET", "SHEETS", "INFO", "CELL"]);
/** They take the range to add up in the size of the one the criterion is for, whatever its own. */
const STRETCHED: ReadonlySet<string> = new Set(["SUMIF", "AVERAGEIF"]);
/** They pass over cells that hold a formula of their own kind. */
const NESTED: ReadonlySet<string> = new Set(["SUBTOTAL", "AGGREGATE"]);
/** They ask whether a cell holds a formula, or which. */
const OF_FORMULAS: ReadonlySet<string> = new Set(["ISFORMULA", "FORMULATEXT"]);

const calls = (c: CellModel, of: ReadonlySet<string>): boolean => c.formula?.functions.some((f) => of.has(f)) === true;

/** The formulas of a sheet whose answer is laid over more cells than their own, or may be. */
const arraysOf = (cells: CellStore): CellModel[] =>
  eachPart(cells, "arrays", [], (p) => [...formulaCells(p)].filter((c) => c.formula?.spill != null || c.formula?.storage === "data_table")).flat();

/** Whether a range is worked out by its corners, as A1:INDEX(B:B,3) is, so that no reference says which cells it has. */
function hasWorkedRange(stored: string): boolean {
  if (!stored.includes(":")) return false;
  const t = tokenizeFormula(stored);
  return t.ok && t.tokens.list.some((x) => x.kind === "op" && stored.slice(x.start, x.end) === ":");
}

/**
 * Whether some formula of the workbook may read cells no reference names, or changes what others come to by being
 * there: then no part of it stands for the whole.
 */
const isWhole = (model: WorkbookModel, graph: DependencyGraph): boolean =>
  once(graph, "whole", [], () => {
    if (graph.opaque.length > 0 || model.names.some((n) => hasWorkedRange(n.formula) || /\b(?:SUMIF|AVERAGEIF)\s*\(/iu.test(n.formula))) return true;
    return model.sheets.some((s) =>
      eachPart(s.cells, "of the book", [], (p) => [...formulaCells(p)].some((c) => c.formula?.storage === "dynamic_array" || calls(c, OF_THE_BOOK) || hasWorkedRange(c.formula?.stored ?? ""))).includes(true),
    );
  });

/** Some cells of a sheet, by row and column. */
class SomeCells implements CellStore {
  readonly #rows = new Map<number, Map<number, CellModel>>();
  #inOrder: Map<number, readonly CellModel[]> | null = null;
  count = 0;

  put(c: CellModel): void {
    const row = this.#rows.get(c.at.row) ?? new Map<number, CellModel>();
    this.#rows.set(c.at.row, row);
    if (!row.has(c.at.col)) this.count++;
    row.set(c.at.col, c);
    this.#inOrder = null;
  }

  has = (row: number, col: number): boolean => this.#rows.get(row)?.has(col) === true;
  get = (row: number, col: number): CellModel | undefined => this.#rows.get(row)?.get(col);

  #sorted(): Map<number, readonly CellModel[]> {
    return (this.#inOrder ??= new Map([...this.#rows].sort(([a], [b]) => a - b).map(([r, cells]) => [r, [...cells.values()].sort((a, b) => a.at.col - b.at.col)])));
  }

  row = (row: number): readonly CellModel[] => this.#sorted().get(row) ?? [];
  rowNumbers = (): readonly number[] => [...this.#sorted().keys()];
  get parts(): readonly CellRows[] {
    return [this];
  }
  where = (): undefined => undefined;
  pieceOf = (): number => 0;
}

/** The ranges a formula reads, that of a sum by a criterion as large as the largest it names. */
function rangesOf(c: CellModel, graph: DependencyGraph): readonly RangeAt[] {
  const ranges = graph.precedents(c.at);
  if (!calls(c, STRETCHED)) return ranges;
  const high = Math.max(...ranges.map((r) => r.bottom - r.top));
  const wide = Math.max(...ranges.map((r) => r.right - r.left));
  return ranges.map((r) => ({ ...r, bottom: r.top + high, right: r.left + wide }));
}

const meets = (a: Omit<RangeAt, "sheet">, b: Omit<RangeAt, "sheet">): boolean =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;

/**
 * The workbook with the cells that `wanted` hang on and no others, all else of it as it is; null where only the whole
 * will do. `known`: a formula's value, where it stands for the formula.
 */
export function partOf(
  model: WorkbookModel,
  graph: DependencyGraph,
  wanted: Iterable<CellAt>,
  known: (c: CellModel) => EngineValue | undefined,
): WorkbookModel | null {
  if (isWhole(model, graph)) return null;
  const sheets = new Map(model.sheets.map((s) => [s.key, s] as const));
  const some = new Map<SheetKey, SomeCells>(model.sheets.map((s) => [s.key, new SomeCells()] as const));
  const queue: CellModel[] = [];
  const formula = (c: CellModel): void => {
    const into = some.get(c.at.sheet);
    if (into === undefined || into.get(c.at.row, c.at.col)?.formula != null) return;
    into.put(c);
    queue.push(c);
  };
  /** The cells of a range, each array that reaches into it whole. */
  const range = ({ sheet, ...r }: RangeAt, reader: CellModel | null): void => {
    const own = sheets.get(sheet);
    const into = some.get(sheet);
    if (own === undefined || into === undefined) return;
    for (const c of cellsIn(own.cells, r)) {
      const had = into.get(c.at.row, c.at.col);
      if (c.formula === null) {
        if (had === undefined) into.put(c);
        continue;
      }
      const stays = reader !== null && (calls(reader, OF_FORMULAS) || (calls(reader, NESTED) && calls(c, NESTED)));
      if (had !== undefined && !stays) continue;
      const v = stays || c.role !== "own" ? undefined : known(c);
      if (v === undefined || v.kind === "blank") formula(c);
      else into.put({ ...c, input: { kind: "empty" }, formula: null, cached: v });
    }
    for (const a of arraysOf(own.cells)) {
      const area = a.formula?.spill ?? a.formula?.dataTable?.ref;
      if (area == null || !meets(area, r) || into.get(a.at.row, a.at.col)?.formula != null) continue;
      formula(a);
      for (const c of cellsIn(own.cells, area)) if (c.formula === null) into.put(c);
    }
  };
  for (const at of wanted) range({ sheet: at.sheet, top: at.row, left: at.col, bottom: at.row, right: at.col }, null);
  // One asked for is worked out whatever is known of it.
  for (const at of wanted) {
    const c = sheets.get(at.sheet)?.cells.get(at.row, at.col);
    if (c?.formula != null) formula(c);
  }
  const read = new Set<string>();
  for (let c = queue.pop(); c !== undefined; c = queue.pop()) {
    // The same list is read by every formula down a column.
    const kind = calls(c, OF_FORMULAS) ? "f" : calls(c, NESTED) ? "n" : "";
    for (const r of rangesOf(c, graph)) {
      const key = `${kind}${r.sheet}!${r.top},${r.left},${r.bottom},${r.right}`;
      if (read.has(key)) continue;
      read.add(key);
      range(r, c);
    }
  }
  return { ...model, sheets: model.sheets.map((s): SheetModel => ({ ...s, cells: some.get(s.key) ?? new SomeCells() })) };
}
